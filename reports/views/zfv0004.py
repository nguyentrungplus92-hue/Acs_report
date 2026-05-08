"""
=============================================================================
  Django views for ZFV0004 - Print Document Report
=============================================================================

Port từ ABAP ZRFV0004.

Pattern phân quyền giống ZFV0001/0002/0003:
  - @require_report_permission → check user có quyền với report
  - @require_company_access    → check user có quyền với Company Code
=============================================================================
"""
from __future__ import annotations
import logging

from django.http import HttpRequest, HttpResponse, HttpResponseBadRequest
from django.shortcuts import render
from django.views.decorators.http import require_http_methods

from reports.decorators import require_report_permission, require_company_access
from reports.core import (
    SAPReportError, ValidationError, AuthorityCheckError,
    MasterDataNotFoundError, SAPConnectionError,
    HTMLRenderer, PDFRenderer,
)
from reports.zfv0004 import (
    PrintDocParamsForm,
    PrintDocParams,
    ZFV0004Report,
    PrintDocExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV004'   # Phai khop voi ReportConfig.code trong DB
TEMPLATE_NAME = 'reports/zfv0004/report_print_doc.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0004/zfv0004_form.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0004_view(request: HttpRequest) -> HttpResponse:
    """
    Single-page view cho Print Document Report.
    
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
        form = PrintDocParamsForm()
    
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
        f"[ZFV0004] User={request.user_perm.username if hasattr(request, 'user_perm') else '?'} "
        f"bukrs={request.POST.get('bukrs')} "
        f"gjahr={request.POST.get('gjahr')} "
        f"belnr={request.POST.get('belnr_from')}-{request.POST.get('belnr_to')} "
        f"format={request.POST.get('output_format')}"
    )
    
    form = PrintDocParamsForm(request.POST)
    if not form.is_valid():
        log.warning(f"[ZFV0004] Form invalid: {form.errors}")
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
        report = ZFV0004Report(params=params, renderer=renderer)
        output = report.execute()
        return _make_response(output, output_format, params)
    
    except ValidationError as e:
        log.warning(f"Validation error in ZFV0004: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=400,
        )
    
    except AuthorityCheckError as e:
        log.warning(f"Authority check failed in ZFV0004: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Authority check failed: {e}", status=403,
        )
    
    except MasterDataNotFoundError as e:
        log.warning(f"Master data error in ZFV0004: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=404,
        )
    
    except SAPConnectionError as e:
        log.error(f"SAP connection error in ZFV0004: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Cannot connect to SAP: {e}", status=503,
        )
    
    except SAPReportError as e:
        log.error(f"SAP report error in ZFV0004: {e}", exc_info=True)
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=500,
        )
    
    except Exception as e:
        log.exception(f"Unexpected error in ZFV0004")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Unexpected error: {type(e).__name__}: {e}",
            status=500,
        )


# ===================================================================
# Helpers
# ===================================================================

def _params_from_form(form: PrintDocParamsForm) -> PrintDocParams:
    """Convert form cleaned_data → PrintDocParams."""
    cd = form.cleaned_data
    return PrintDocParams(
        bukrs=cd['bukrs'],
        gjahr=cd['gjahr'],
        belnr_from=cd.get('belnr_from', ''),
        belnr_to=cd.get('belnr_to', ''),
        blart_from=cd.get('blart_from', ''),
        blart_to=cd.get('blart_to', ''),
        budat_from=cd.get('budat_from'),
        budat_to=cd.get('budat_to'),
        cpudt_from=cd.get('cpudt_from'),
        cpudt_to=cd.get('cpudt_to'),
        usnam_from=cd.get('usnam_from', ''),
        usnam_to=cd.get('usnam_to', ''),
        lines_per_page=cd['lines_per_page'],
        ktopl=cd['ktopl'],
        print_date_stamp=cd.get('print_date_stamp', False),
    )


def _make_renderer(output_format: str):
    """Tao renderer phu hop."""
    if output_format == 'html':
        return HTMLRenderer(TEMPLATE_NAME)
    elif output_format == 'pdf':
        return PDFRenderer(TEMPLATE_NAME, orientation='Landscape')
    elif output_format == 'excel':
        return PrintDocExcelRenderer()
    return None


def _make_response(output, output_format: str, params: PrintDocParams) -> HttpResponse:
    """Build HTTP response."""
    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')
    
    elif output_format == 'pdf':
        response = HttpResponse(output, content_type='application/pdf')
        filename = f"zfv0004_{params.bukrs}_{params.gjahr}.pdf"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    
    elif output_format == 'excel':
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        filename = f"zfv0004_{params.bukrs}_{params.gjahr}.xlsx"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    
    return HttpResponseBadRequest(f"Unknown format: {output_format}")
