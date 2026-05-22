"""
ZFV0010 - Expense Detail List (CCA) View.
Port tu ABAP ZRFV0010.

Khac voi cac report khac: KHONG co PDF output (matrix qua rong).
Chi co HTML va Excel.
"""
from __future__ import annotations
import logging

from django.http import HttpRequest, HttpResponse, HttpResponseBadRequest
from django.shortcuts import render
from django.views.decorators.http import require_http_methods

from reports.decorators import require_report_permission, require_company_access
from reports.core import (
    SAPReportError, ValidationError, AuthorityCheckError,
    MasterDataNotFoundError,
    HTMLRenderer,
)
from reports.zfv0010 import (
    ExpenseDetailParamsForm,
    ExpenseDetailParams,
    ExpenseDetailReport,
    ExpenseDetailExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV010'
TEMPLATE_NAME = 'reports/zfv0010/report_expense_detail.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0010/zfv0010_form.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0010_view(request: HttpRequest) -> HttpResponse:
    """ZFV0010 Expense Detail List view."""
    if request.method == 'GET':
        return _render_selection_screen(request)
    return _process_form_submission(request)


def _render_selection_screen(request):
    form = ExpenseDetailParamsForm()
    return render(request, SELECTION_SCREEN_TEMPLATE, {
        'form': form,
        'user_perm': request.user_perm,
        'report': request.report_config,
        'effective_perm': request.effective_perm,
        'allowed_companies': request.user_perm._parse_text_list(
            request.user_perm.allowed_company_codes
        ),
    })


@require_company_access(param_name='bukrs')
def _process_form_submission(request):
    form = ExpenseDetailParamsForm(request.POST)
    if not form.is_valid():
        return _render_with_error(request, form, 'Du lieu khong hop le', 400)
    
    # NOTE: KHONG co option 'pdf' - report nay khong support PDF
    output_format = request.POST.get('output_format', 'html')
    
    if output_format not in ('html', 'excel'):
        return HttpResponseBadRequest(
            f"Format khong ho tro (chi html/excel): {output_format}"
        )
    
    action_perm_map = {
        'html':  'can_view',
        'excel': 'can_export_excel',
    }
    required_action = action_perm_map.get(output_format)
    if required_action and not request.effective_perm.get(required_action):
        return _render_with_error(
            request, form,
            f'Ban khong co quyen export {output_format.upper()}',
            403,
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
    except ValidationError as e:
        return _render_with_error(request, form, str(e), 400)
    except AuthorityCheckError as e:
        return _render_with_error(request, form, str(e), 403)
    except MasterDataNotFoundError as e:
        return _render_with_error(request, form, str(e), 404)
    except SAPReportError as e:
        log.exception("Loi ZFV0010 Expense Detail")
        return _render_with_error(request, form, f"Loi he thong: {e}", 500)
    
    return _build_response(output, output_format, params)


def _params_from_form(form):
    cd = form.cleaned_data
    return ExpenseDetailParams(
        bukrs=cd['bukrs'],
        gjahr=cd['gjahr'],
        monat_from=cd['monat_from'],
        monat_to=cd['monat_to'],
        kostl_from=cd.get('kostl_from', '') or '',
        kostl_to=cd.get('kostl_to', '') or '',
        kolen=cd['kolen'],
        versn=cd['versn'],
        output_mode=cd['output_mode'],
        print_date_stamp=cd['print_date_stamp'],
        ktopl=cd['ktopl'],
        cosp_lednr=cd['cosp_lednr'],
        cosp_wrttp=cd['cosp_wrttp'],
        cosp_versn=cd['cosp_versn'],
        cosp_vrgng=cd['cosp_vrgng'],
        coss_lednr=cd['coss_lednr'],
        coss_wrttp=cd['coss_wrttp'],
        coss_versn=cd['coss_versn'],
        coss_vrgng=cd['coss_vrgng'],
    )


def _make_renderer(output_format):
    if output_format == 'html':
        return HTMLRenderer(template_name=TEMPLATE_NAME)
    if output_format == 'excel':
        return ExpenseDetailExcelRenderer()
    return None


def _build_response(output, output_format, params):
    filename = (
        f'zfv0010_{params.bukrs}_{params.gjahr}_'
        f'{params.monat_from:02d}-{params.monat_to:02d}'
    )
    
    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')
    
    # excel
    resp = HttpResponse(
        output,
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{filename}.xlsx"'
    return resp


def _render_with_error(request, form, message, status):
    return render(request, SELECTION_SCREEN_TEMPLATE, {
        'form': form,
        'error_message': message,
        'user_perm': getattr(request, 'user_perm', None),
        'report': getattr(request, 'report_config', None),
        'effective_perm': getattr(request, 'effective_perm', None),
    }, status=status)
