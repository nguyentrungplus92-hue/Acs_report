"""
ZFV0001 - Company Balance Sheet View.
Port từ ABAP ZRFV0001.

Pattern phân quyền:
- @require_report_permission → check user có quyền với report
- @require_company_access → check user có quyền với Company Code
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
    HTMLRenderer, PDFRenderer,
)
from reports.zfv0001 import (
    BalanceSheetParamsForm,
    BalanceSheetParams,
    BalanceSheetReport,
    BalanceSheetExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV001'
TEMPLATE_NAME = 'reports/zfv0001/report.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0001/selection_screen.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0001_view(request: HttpRequest) -> HttpResponse:
    """ZFV0001 Balance Sheet view."""
    if request.method == 'GET':
        return _render_selection_screen(request)
    return _process_form_submission(request)


def _render_selection_screen(request):
    form = BalanceSheetParamsForm()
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
    form = BalanceSheetParamsForm(request.POST)
    if not form.is_valid():
        return _render_with_error(request, form, 'Dữ liệu không hợp lệ', 400)

    output_format = request.POST.get('output_format', 'html')

    action_perm_map = {
        'html': 'can_view',
        'pdf': 'can_export_pdf',
        'excel': 'can_export_excel',
    }
    required_action = action_perm_map.get(output_format)
    if required_action and not request.effective_perm.get(required_action):
        return _render_with_error(
            request, form,
            f'Bạn không có quyền export {output_format.upper()}',
            403,
        )

    params = _params_from_form(form)
    renderer = _make_renderer(output_format)
    if renderer is None:
        return HttpResponseBadRequest(f"Format không hỗ trợ: {output_format}")

    try:
        report = BalanceSheetReport(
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
        log.exception("Lỗi ZFV0001 Balance Sheet")
        return _render_with_error(request, form, f"Lỗi hệ thống: {e}", 500)

    return _build_response(output, output_format, params)


def _params_from_form(form):
    cd = form.cleaned_data
    return BalanceSheetParams(
        bukrs=cd['bukrs'],
        year=cd['year'],
        month=cd['month'],
        versn=cd['versn'],
        business_areas=cd['business_areas'],
        print_date_stamp=cd['print_date_stamp'],
        rldnr=cd['rldnr'],
        rrcty=cd['rrcty'],
        rvers=cd['rvers'],
        rpmax=cd['rpmax'],
    )


def _make_renderer(output_format):
    if output_format == 'html':
        return HTMLRenderer(template_name=TEMPLATE_NAME)
    if output_format == 'pdf':
        return PDFRenderer(template_name=TEMPLATE_NAME)
    if output_format == 'excel':
        return BalanceSheetExcelRenderer()
    return None


def _build_response(output, output_format, params):
    filename = f'zfv0001_{params.bukrs}_{params.year}_{params.month:02d}'

    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')

    if output_format == 'pdf':
        resp = HttpResponse(output, content_type='application/pdf')
        resp['Content-Disposition'] = f'attachment; filename="{filename}.pdf"'
        return resp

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
