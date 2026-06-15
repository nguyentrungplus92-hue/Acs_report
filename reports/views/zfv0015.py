"""
Django views for ZFV0015 - Asset Proof List.
Port from ABAP ZRFV0015 (Tcode: ZFV015).
"""
from __future__ import annotations
import logging
from datetime import date

from django.http import HttpRequest, HttpResponse, HttpResponseBadRequest
from django.shortcuts import render
from django.views.decorators.http import require_http_methods

from reports.decorators import require_report_permission, require_company_access
from reports.core import (
    SAPReportError, ValidationError, AuthorityCheckError,
    MasterDataNotFoundError, SAPConnectionError,
    HTMLRenderer,
)
from reports.zfv0015 import (
    AssetProofParamsForm,
    AssetProofParams,
    AssetProofReport,
    AssetProofExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV015'
TEMPLATE_NAME = 'reports/zfv0015/report_asset_proof.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0015/zfv0015_form.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0015_view(request: HttpRequest) -> HttpResponse:
    if request.method == 'GET':
        return _render_selection_screen(request)
    return _process_form_submission(request)


def _render_selection_screen(request, form=None, error_message=None, status=200):
    if form is None:
        today = date.today()
        initial = {
            'ryear': today.year,
            'monat': today.month,
            'date_mode': 'period',
            'incl_fixed': True,
            'incl_leased': True,
            'incl_die': True,
            'proof_mode': 'master',
        }
        form = AssetProofParamsForm(initial=initial)
    
    context = {
        'form': form,
        'user_perm': request.user_perm,
        'report': request.report_config,
        'effective_perm': request.effective_perm,
        'allowed_companies': request.user_perm._parse_text_list(
            request.user_perm.allowed_company_codes
        ),
    }
    if error_message:
        context['error_message'] = error_message
    
    return render(request, SELECTION_SCREEN_TEMPLATE, context, status=status)


@require_company_access(param_name='bukrs')
def _process_form_submission(request: HttpRequest) -> HttpResponse:
    log.info(
        f"[ZFV0015] User={request.user_perm.username} "
        f"bukrs={request.POST.get('bukrs')} "
        f"date_mode={request.POST.get('date_mode')} "
        f"proof_mode={request.POST.get('proof_mode')} "
        f"format={request.POST.get('output_format')}"
    )
    
    form = AssetProofParamsForm(request.POST)
    if not form.is_valid():
        return _render_selection_screen(
            request, form=form,
            error_message='Vui long kiem tra lai cac truong nhap.',
            status=400,
        )
    
    output_format = request.POST.get('output_format', 'html')
    action_perm_map = {
        'html': 'can_view',
        'excel': 'can_export_excel',
    }
    required_action = action_perm_map.get(output_format)
    if required_action is None:
        return HttpResponseBadRequest(f"Format khong ho tro: {output_format}")
    if not request.effective_perm.get(required_action):
        return _render_selection_screen(
            request, form=form,
            error_message=f'Ban khong co quyen export {output_format.upper()}',
            status=403,
        )
    
    params = _params_from_form(form)
    renderer = _make_renderer(output_format)
    if renderer is None:
        return HttpResponseBadRequest(f"Format khong ho tro: {output_format}")
    
    try:
        report = AssetProofReport(
            params=params,
            renderer=renderer,
            user_context={
                'username': request.user_perm.username,
                'display_name': request.user_perm.display_name,
                'is_admin': request.user_perm.is_admin,
                'allowed_business_areas': request.user_perm.get_allowed_business_areas(),
            },
        )
        output = report.execute()
        return _make_response(output, output_format, params)
    
    except ValidationError as e:
        return _render_selection_screen(request, form=form, error_message=str(e), status=400)
    except AuthorityCheckError as e:
        return _render_selection_screen(request, form=form,
            error_message=f"Authority check failed: {e}", status=403)
    except MasterDataNotFoundError as e:
        return _render_selection_screen(request, form=form, error_message=str(e), status=404)
    except SAPConnectionError as e:
        return _render_selection_screen(request, form=form,
            error_message=f"Cannot connect to SAP: {e}", status=503)
    except SAPReportError as e:
        log.error(f"SAP report error in ZFV0015: {e}", exc_info=True)
        return _render_selection_screen(request, form=form, error_message=str(e), status=500)
    except Exception as e:
        log.exception(f"Unexpected error in ZFV0015")
        return _render_selection_screen(request, form=form,
            error_message=f"Unexpected error: {type(e).__name__}: {e}",
            status=500)


def _params_from_form(form: AssetProofParamsForm) -> AssetProofParams:
    cd = form.cleaned_data
    
    proof_mode = cd['proof_mode']
    # Form: proof_mode = 'master' or 'proof'
    # AssetProofParams.proof_mode = MODE_MASTER ('master') if master
    # else use first checkbox of increase/decrease (params dispatch handled in aggregator)
    if proof_mode == 'master':
        actual_mode = 'master'
    else:
        actual_mode = 'proof_list'  # mark as not-master; aggregator handles incre/decre flags
    
    return AssetProofParams(
        bukrs=cd['bukrs'],
        date_mode=cd['date_mode'],
        ryear=cd.get('ryear') or 0,
        monat=cd.get('monat') or 0,
        date_from=cd.get('date_from'),
        date_to=cd.get('date_to'),
        incl_fixed=cd.get('incl_fixed', False),
        incl_leased=cd.get('incl_leased', False),
        incl_die=cd.get('incl_die', False),
        proof_mode=actual_mode,
        incl_increase=cd.get('incl_increase', False),
        incl_decrease=cd.get('incl_decrease', False),
    )


def _make_renderer(output_format: str):
    if output_format == 'html':
        return HTMLRenderer(TEMPLATE_NAME)
    elif output_format == 'excel':
        return AssetProofExcelRenderer()
    return None


def _make_response(output, output_format, params):
    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')
    elif output_format == 'excel':
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        if params.date_mode == 'period':
            date_part = f'{params.ryear}_P{params.monat:02d}'
        else:
            date_part = params.date_from.strftime('%Y%m%d') if params.date_from else 'na'
        filename = f"zfv0015_{params.bukrs}_{date_part}.xlsx"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    return HttpResponseBadRequest(f"Unknown format: {output_format}")
