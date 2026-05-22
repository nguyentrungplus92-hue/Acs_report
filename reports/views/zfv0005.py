"""
=============================================================================
  Django views for ZFV0005 - Bankroll Status Daily Report
=============================================================================

Port từ ABAP ZRFV0005.

Pattern phân quyền giống ZFV0001/0002/0003/0004:
  - @require_report_permission → check user có quyền với report
  - @require_company_access    → check user có quyền với Company Code
=============================================================================
"""
from __future__ import annotations
import logging
from datetime import date, timedelta

from django.http import HttpRequest, HttpResponse, HttpResponseBadRequest
from django.shortcuts import render
from django.views.decorators.http import require_http_methods

from reports.decorators import require_report_permission, require_company_access
from reports.core import (
    SAPReportError, ValidationError, AuthorityCheckError,
    MasterDataNotFoundError, SAPConnectionError,
    HTMLRenderer, PDFRenderer,
)
from reports.zfv0005 import (
    BankrollParamsForm,
    BankrollParams,
    ZFV0005Report,
    BankrollExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV005'   # Phai khop voi ReportConfig.code trong DB
TEMPLATE_NAME = 'reports/zfv0005/report_bankroll.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0005/zfv0005_form.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0005_view(request: HttpRequest) -> HttpResponse:
    """
    Single-page view cho Bankroll Status Daily Report.
    
    GET  → Selection Screen
    POST → process form, render output
    """
    if request.method == 'GET':
        return _render_selection_screen(request)
    
    return _process_form_submission(request)


# ===================================================================
# GET handler
# ===================================================================

def _render_selection_screen(
    request: HttpRequest, form=None, error_message=None, status=200
) -> HttpResponse:
    """Render form input."""
    if form is None:
        # Default: hom qua
        initial = {
            'key_date': (date.today() - timedelta(days=1)).strftime('%Y-%m-%d'),
        }
        form = BankrollParamsForm(initial=initial)
    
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


# ===================================================================
# POST handler
# ===================================================================

@require_company_access(param_name='bukrs')
def _process_form_submission(request: HttpRequest) -> HttpResponse:
    """Validate form + check company access + execute report."""
    log.info(
        f"[ZFV0005] User={request.user_perm.username if hasattr(request, 'user_perm') else '?'} "
        f"bukrs={request.POST.get('bukrs')} "
        f"key_date={request.POST.get('key_date')} "
        f"hkont={request.POST.get('hkont_from')}-{request.POST.get('hkont_to')} "
        f"format={request.POST.get('output_format')}"
    )
    
    form = BankrollParamsForm(request.POST)
    if not form.is_valid():
        log.warning(f"[ZFV0005] Form invalid: {form.errors}")
        return _render_selection_screen(
            request, form=form,
            error_message='Dữ liệu không hợp lệ',
            status=400,
        )
    
    output_format = request.POST.get('output_format', 'html')
    
    # Check action permission
    action_perm_map = {
        'html':  'can_view',
        'pdf':   'can_export_pdf',
        'excel': 'can_export_excel',
    }
    required_action = action_perm_map.get(output_format)
    if required_action and not request.effective_perm.get(required_action):
        return _render_selection_screen(
            request, form=form,
            error_message=f'Bạn không có quyền export {output_format.upper()}',
            status=403,
        )
    
    # Build params + execute
    params = _params_from_form(form)
    renderer = _make_renderer(output_format)
    
    if renderer is None:
        return HttpResponseBadRequest(f"Format không hỗ trợ: {output_format}")
    
    try:
        report = ZFV0005Report(params=params, renderer=renderer)
        output = report.execute()
        return _make_response(output, output_format, params)
    
    except ValidationError as e:
        log.warning(f"Validation error in ZFV0005: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=400,
        )
    
    except AuthorityCheckError as e:
        log.warning(f"Authority check failed in ZFV0005: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Authority check failed: {e}", status=403,
        )
    
    except MasterDataNotFoundError as e:
        log.warning(f"Master data error in ZFV0005: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=404,
        )
    
    except SAPConnectionError as e:
        log.error(f"SAP connection error in ZFV0005: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Cannot connect to SAP: {e}", status=503,
        )
    
    except SAPReportError as e:
        log.error(f"SAP report error in ZFV0005: {e}", exc_info=True)
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=500,
        )
    
    except Exception as e:
        log.exception(f"Unexpected error in ZFV0005")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Unexpected error: {type(e).__name__}: {e}",
            status=500,
        )


# ===================================================================
# Helpers
# ===================================================================

def _params_from_form(form: BankrollParamsForm) -> BankrollParams:
    """Convert form cleaned_data → BankrollParams."""
    cd = form.cleaned_data
    return BankrollParams(
        bukrs=cd['bukrs'],
        key_date=cd['key_date'],
        hkont_from=cd.get('hkont_from', ''),
        hkont_to=cd.get('hkont_to', ''),
        ktopl=cd['ktopl'],
        waers=cd['waers'],
        rldnr=cd['rldnr'],
        rrcty=cd['rrcty'],
        rvers=cd['rvers'],
        print_date_stamp=cd.get('print_date_stamp', False),
        # SELECT-OPTIONS patterns (parsed tu textareas)
        borro_patterns=cd.get('borro_input', None),
        cash_patterns=cd.get('cash_input', None),
        dpst_patterns=cd.get('dpst_input', None),
        time_deposit_patterns=cd.get('time_deposit_input', None),
        borr2_patterns=cd.get('borr2_input', None),
        hkont_patterns=cd.get('hkont_input', None),
    )


def _make_renderer(output_format: str):
    """Tao renderer phu hop."""
    if output_format == 'html':
        return HTMLRenderer(TEMPLATE_NAME)
    elif output_format == 'pdf':
        return PDFRenderer(TEMPLATE_NAME, orientation='Landscape')
    elif output_format == 'excel':
        return BankrollExcelRenderer()
    return None


def _make_response(output, output_format: str, params: BankrollParams) -> HttpResponse:
    """Build HTTP response."""
    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')
    
    elif output_format == 'pdf':
        response = HttpResponse(output, content_type='application/pdf')
        filename = f"zfv0005_{params.bukrs}_{params.key_date.strftime('%Y%m%d')}.pdf"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    
    elif output_format == 'excel':
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        filename = f"zfv0005_{params.bukrs}_{params.key_date.strftime('%Y%m%d')}.xlsx"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    
    return HttpResponseBadRequest(f"Unknown format: {output_format}")
