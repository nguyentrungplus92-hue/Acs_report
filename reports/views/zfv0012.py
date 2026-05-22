"""
Django views for ZFV0012 - Profit Center Increase/Decrease list.
Port from ABAP ZRFV0012 (Tcode: ZFV012).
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
from reports.zfv0012 import (
    IncreaseDecreaseParamsForm,
    IncreaseDecreaseParams,
    IncreaseDecreaseReport,
    IncreaseDecreaseExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV012'
TEMPLATE_NAME = 'reports/zfv0012/report_increase_decrease.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0012/zfv0012_form.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0012_view(request: HttpRequest) -> HttpResponse:
    if request.method == 'GET':
        return _render_selection_screen(request)
    return _process_form_submission(request)


def _render_selection_screen(request, form=None, error_message=None, status=200):
    if form is None:
        today = date.today()
        initial = {
            'gjahr': today.year,
            'monat_from': today.month,
            'monat_to': today.month,
        }
        form = IncreaseDecreaseParamsForm(initial=initial)
    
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
        f"[ZFV0012] User={request.user_perm.username} "
        f"bukrs={request.POST.get('bukrs')} "
        f"period={request.POST.get('gjahr')}/"
        f"{request.POST.get('monat_from')}-{request.POST.get('monat_to')} "
        f"setnm={request.POST.get('setnm')} "
        f"format={request.POST.get('output_format')}"
    )
    
    form = IncreaseDecreaseParamsForm(request.POST)
    if not form.is_valid():
        return _render_selection_screen(
            request, form=form,
            error_message='Du lieu khong hop le',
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
        report = IncreaseDecreaseReport(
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
        log.error(f"SAP report error in ZFV0012: {e}", exc_info=True)
        return _render_selection_screen(request, form=form, error_message=str(e), status=500)
    except Exception as e:
        log.exception(f"Unexpected error in ZFV0012")
        return _render_selection_screen(request, form=form,
            error_message=f"Unexpected error: {type(e).__name__}: {e}",
            status=500)


def _params_from_form(form: IncreaseDecreaseParamsForm) -> IncreaseDecreaseParams:
    cd = form.cleaned_data
    return IncreaseDecreaseParams(
        bukrs=cd['bukrs'],
        gjahr=cd['gjahr'],
        monat_from=cd['monat_from'],
        monat_to=cd['monat_to'],
        versn=cd['versn'],
        bukrs_group=cd['bukrs_group'],
        setnm=cd['setnm'],
        display_mode=cd['display_mode'],
        hide_zero_pc=cd.get('hide_zero_pc', False),
        print_date_stamp=cd.get('print_date_stamp', False),
        stcls=cd['stcls'],
        rldnr=cd['rldnr'],
        rrcty=cd['rrcty'],
        rvers=cd['rvers'],
        stagr=cd['stagr'],
        ktopl=cd['ktopl'],
        p_grp=cd['p_grp'],
        s_grp=cd['s_grp'],
    )


def _make_renderer(output_format: str):
    if output_format == 'html':
        return HTMLRenderer(TEMPLATE_NAME)
    elif output_format == 'excel':
        return IncreaseDecreaseExcelRenderer()
    return None


def _make_response(output, output_format, params):
    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')
    elif output_format == 'excel':
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        filename = (
            f"zfv0012_{params.bukrs}_{params.gjahr}_"
            f"P{params.monat_from:02d}-{params.monat_to:02d}.xlsx"
        )
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    return HttpResponseBadRequest(f"Unknown format: {output_format}")
