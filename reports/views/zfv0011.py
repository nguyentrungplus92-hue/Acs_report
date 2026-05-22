"""
=============================================================================
  Django views for ZFV0011 - Expense Detail List (PCA)
=============================================================================

Port tu ABAP ZRFV0011 (Tcode: ZFV011).

Pattern phan quyen giong ZFV0001..ZFV0010:
  - @require_report_permission → check user co quyen voi report
  - @require_company_access    → check user co quyen voi Company Code

ZFV0011 (PCA) khac ZFV0010 (CCA):
  - Profit Center thay vi Cost Center
  - GLPCT (1 table) thay vi COSP+COSS+ONRKS
  - PRLEN max=5 thay vi KOLEN max=10

CHI co HTML + Excel (KHONG co PDF - layout matrix qua rong).
=============================================================================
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
from reports.zfv0011 import (
    ExpenseDetailParamsForm,
    ExpenseDetailParams,
    ExpenseDetailReport,
    ExpenseDetailExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV011'
TEMPLATE_NAME = 'reports/zfv0011/report_expense_detail_pca.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0011/zfv0011_form.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0011_view(request: HttpRequest) -> HttpResponse:
    """
    Single-page view cho Expense Detail List (PCA).
    
    GET  → Selection Screen
    POST → process form, render output (HTML or Excel)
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
        today = date.today()
        initial = {
            'gjahr': today.year,
            'monat_from': today.month,
            'monat_to': today.month,
        }
        form = ExpenseDetailParamsForm(initial=initial)
    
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
        f"[ZFV0011] User={request.user_perm.username if hasattr(request, 'user_perm') else '?'} "
        f"bukrs={request.POST.get('bukrs')} "
        f"period={request.POST.get('gjahr')}/"
        f"{request.POST.get('monat_from')}-{request.POST.get('monat_to')} "
        f"format={request.POST.get('output_format')}"
    )
    
    form = ExpenseDetailParamsForm(request.POST)
    if not form.is_valid():
        log.warning(f"[ZFV0011] Form invalid: {form.errors}")
        return _render_selection_screen(
            request, form=form,
            error_message='Du lieu khong hop le',
            status=400,
        )
    
    output_format = request.POST.get('output_format', 'html')
    
    # ZFV0011 only supports HTML + Excel (no PDF)
    action_perm_map = {
        'html':  'can_view',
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
        report = ExpenseDetailReport(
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
        log.warning(f"Validation error in ZFV0011: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=400,
        )
    
    except AuthorityCheckError as e:
        log.warning(f"Authority check failed in ZFV0011: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Authority check failed: {e}", status=403,
        )
    
    except MasterDataNotFoundError as e:
        log.warning(f"Master data error in ZFV0011: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=404,
        )
    
    except SAPConnectionError as e:
        log.error(f"SAP connection error in ZFV0011: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Cannot connect to SAP: {e}", status=503,
        )
    
    except SAPReportError as e:
        log.error(f"SAP report error in ZFV0011: {e}", exc_info=True)
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=500,
        )
    
    except Exception as e:
        log.exception(f"Unexpected error in ZFV0011")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Unexpected error: {type(e).__name__}: {e}",
            status=500,
        )


# ===================================================================
# Helpers
# ===================================================================

def _params_from_form(form: ExpenseDetailParamsForm) -> ExpenseDetailParams:
    """Convert form cleaned_data → ExpenseDetailParams."""
    cd = form.cleaned_data
    return ExpenseDetailParams(
        bukrs=cd['bukrs'],
        gjahr=cd['gjahr'],
        monat_from=cd['monat_from'],
        monat_to=cd['monat_to'],
        prctr_from=cd.get('prctr_from', '') or '',
        prctr_to=cd.get('prctr_to', '') or '',
        prlen=cd['prlen'],
        versn=cd['versn'],
        print_date_stamp=cd.get('print_date_stamp', False),
        ktopl=cd['ktopl'],
        # GLPCT advanced filters
        glpct_rldnr=cd['glpct_rldnr'],
        glpct_rrcty=cd['glpct_rrcty'],
        glpct_rvers=cd['glpct_rvers'],
        glpct_rpmax=cd['glpct_rpmax'],
        glpct_hoart_from=cd['glpct_hoart_from'],
        glpct_hoart_to=cd['glpct_hoart_to'],
    )


def _make_renderer(output_format: str):
    """Tao renderer phu hop. ZFV0011 chi co HTML + Excel."""
    if output_format == 'html':
        return HTMLRenderer(TEMPLATE_NAME)
    elif output_format == 'excel':
        return ExpenseDetailExcelRenderer()
    return None


def _make_response(output, output_format: str, params: ExpenseDetailParams) -> HttpResponse:
    """Build HTTP response."""
    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')
    
    elif output_format == 'excel':
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        filename = (
            f"zfv0011_{params.bukrs}_{params.gjahr}_"
            f"P{params.monat_from:02d}-{params.monat_to:02d}.xlsx"
        )
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    
    return HttpResponseBadRequest(f"Unknown format: {output_format}")
