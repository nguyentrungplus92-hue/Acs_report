"""
=============================================================================
  Django views for ZFV0003 - Expenses List Report
=============================================================================

Port từ ABAP ZRFV0003.

Pattern phân quyền giống ZFV0001/ZFV0002:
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
    MasterDataNotFoundError, FinancialStatementVersionError,
    SAPConnectionError,
    HTMLRenderer, PDFRenderer,
)
from reports.zfv0003 import (
    ExpensesParamsForm,
    ExpensesParams,
    ZFV0003Report,
    ExpensesExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV003'   # Phai khop voi ReportConfig.code trong DB
TEMPLATE_NAME = 'reports/zfv0003/report_expenses.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0003/zfv0003_form.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0003_view(request: HttpRequest) -> HttpResponse:
    """
    Single-page view cho Expenses Report.
    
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
        form = ExpensesParamsForm()
    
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
    # DEBUG log
    log.info(
        f"[ZFV0003] User={request.user_perm.username if hasattr(request, 'user_perm') else '?'} "
        f"bukrs={request.POST.get('bukrs')} "
        f"period={request.POST.get('year')}/{request.POST.get('month')} "
        f"mode={request.POST.get('mode')} "
        f"hide_zero={request.POST.get('hide_zero_accounts')} "
        f"format={request.POST.get('output_format')}"
    )
    
    form = ExpensesParamsForm(request.POST)
    if not form.is_valid():
        log.warning(f"[ZFV0003] Form invalid: {form.errors}")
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
        report = ZFV0003Report(params=params, renderer=renderer)
        output = report.execute()
        return _make_response(output, output_format, params)
    
    except ValidationError as e:
        log.warning(f"Validation error in ZFV0003: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=400,
        )
    
    except AuthorityCheckError as e:
        log.warning(f"Authority check failed in ZFV0003: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Authority check failed: {e}", status=403,
        )
    
    except (MasterDataNotFoundError, FinancialStatementVersionError) as e:
        log.warning(f"Master data error in ZFV0003: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=404,
        )
    
    except SAPConnectionError as e:
        log.error(f"SAP connection error in ZFV0003: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Cannot connect to SAP: {e}", status=503,
        )
    
    except SAPReportError as e:
        log.error(f"SAP report error in ZFV0003: {e}", exc_info=True)
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=500,
        )
    
    except Exception as e:
        log.exception(f"Unexpected error in ZFV0003")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Unexpected error: {type(e).__name__}: {e}",
            status=500,
        )


# ===================================================================
# Helpers
# ===================================================================

def _params_from_form(form: ExpensesParamsForm) -> ExpensesParams:
    """Convert form cleaned_data → ExpensesParams."""
    cd = form.cleaned_data
    return ExpensesParams(
        bukrs=cd['bukrs'],
        year=cd['year'],
        month=cd['month'],
        versn=cd['versn'],
        mode=cd['mode'],
        business_areas=cd['business_areas'],
        print_date_stamp=cd['print_date_stamp'],
        hide_zero_accounts=cd['hide_zero_accounts'],
        rldnr=cd['rldnr'],
        rrcty=cd['rrcty'],
        rvers=cd['rvers'],
        rpmax=cd['rpmax'],
    )


def _make_renderer(output_format: str):
    """Tao renderer phu hop."""
    if output_format == 'html':
        return HTMLRenderer(TEMPLATE_NAME)
    elif output_format == 'pdf':
        return PDFRenderer(TEMPLATE_NAME, orientation='Landscape')
    elif output_format == 'excel':
        return ExpensesExcelRenderer()
    return None


def _make_response(output, output_format: str, params: ExpensesParams) -> HttpResponse:
    """Build HTTP response."""
    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')
    
    elif output_format == 'pdf':
        response = HttpResponse(output, content_type='application/pdf')
        filename = f"zfv0003_{params.bukrs}_{params.year}_{params.month:02d}.pdf"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    
    elif output_format == 'excel':
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        filename = f"zfv0003_{params.bukrs}_{params.year}_{params.month:02d}.xlsx"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    
    return HttpResponseBadRequest(f"Unknown format: {output_format}")
