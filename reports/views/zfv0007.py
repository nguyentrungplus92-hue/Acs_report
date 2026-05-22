"""
=============================================================================
  Django views for ZFV0007 - Fixed Asset Depreciation List
=============================================================================

Port từ ABAP ZRFV0007 (Tcode: ZFV007).

Pattern phân quyền giống ZFV0001/0002/0003/0004/0005:
  - @require_report_permission → check user có quyền với report
  - @require_company_access    → check user có quyền với Company Code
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
from reports.zfv0007 import (
    AssetParamsForm,
    AssetParams,
    ZFV0007Report,
    AssetExcelRenderer,
)


log = logging.getLogger(__name__)

REPORT_CODE = 'ZFV007'
TEMPLATE_NAME = 'reports/zfv0007/report_fixed_asset.html'
SELECTION_SCREEN_TEMPLATE = 'reports/zfv0007/zfv0007_form.html'


@require_http_methods(['GET', 'POST'])
@require_report_permission(REPORT_CODE, action='view')
def zfv0007_view(request: HttpRequest) -> HttpResponse:
    """
    Single-page view cho Fixed Asset Depreciation List.
    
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
        # Default: nam + thang hien tai
        today = date.today()
        initial = {
            'gjahr': str(today.year),
            'month': f'{today.month:02d}',
        }
        form = AssetParamsForm(initial=initial)
    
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
        f"[ZFV0007] User={request.user_perm.username if hasattr(request, 'user_perm') else '?'} "
        f"bukrs={request.POST.get('bukrs')} "
        f"period={request.POST.get('gjahr')}/{request.POST.get('month')} "
        f"format={request.POST.get('output_format')}"
    )
    
    form = AssetParamsForm(request.POST)
    if not form.is_valid():
        log.warning(f"[ZFV0007] Form invalid: {form.errors}")
        return _render_selection_screen(
            request, form=form,
            error_message='Dữ liệu không hợp lệ',
            status=400,
        )
    
    output_format = request.POST.get('output_format', 'html')
    
    # Check action permission (ZFV0007 only supports HTML + Excel, no PDF)
    action_perm_map = {
        'html':  'can_view',
        'excel': 'can_export_excel',
    }
    required_action = action_perm_map.get(output_format)
    if required_action is None:
        return HttpResponseBadRequest(f"Format không hỗ trợ: {output_format}")
    if not request.effective_perm.get(required_action):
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
        report = ZFV0007Report(params=params, renderer=renderer)
        output = report.execute()
        return _make_response(output, output_format, params)
    
    except ValidationError as e:
        log.warning(f"Validation error in ZFV0007: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=400,
        )
    
    except AuthorityCheckError as e:
        log.warning(f"Authority check failed in ZFV0007: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Authority check failed: {e}", status=403,
        )
    
    except MasterDataNotFoundError as e:
        log.warning(f"Master data error in ZFV0007: {e}")
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=404,
        )
    
    except SAPConnectionError as e:
        log.error(f"SAP connection error in ZFV0007: {e}")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Cannot connect to SAP: {e}", status=503,
        )
    
    except SAPReportError as e:
        log.error(f"SAP report error in ZFV0007: {e}", exc_info=True)
        return _render_selection_screen(
            request, form=form, error_message=str(e), status=500,
        )
    
    except Exception as e:
        log.exception(f"Unexpected error in ZFV0007")
        return _render_selection_screen(
            request, form=form,
            error_message=f"Unexpected error: {type(e).__name__}: {e}",
            status=500,
        )


# ===================================================================
# Helpers
# ===================================================================

def _params_from_form(form: AssetParamsForm) -> AssetParams:
    """Convert form cleaned_data → AssetParams."""
    cd = form.cleaned_data
    return AssetParams(
        bukrs=cd['bukrs'],
        gjahr=cd['gjahr'],
        month=cd['month'],
        # SELECT-OPTIONS as ranges
        anln1_from=cd.get('anln1_from', '').strip(),
        anln1_to=cd.get('anln1_to', '').strip(),
        anln2_from=cd.get('anln2_from', '').strip(),
        anln2_to=cd.get('anln2_to', '').strip(),
        aktiv_from=cd.get('aktiv_from'),
        aktiv_to=cd.get('aktiv_to'),
        anlkl_from=cd.get('anlkl_from', '').strip(),
        anlkl_to=cd.get('anlkl_to', '').strip(),
        lifnr_from=cd.get('lifnr_from', '').strip(),
        lifnr_to=cd.get('lifnr_to', '').strip(),
        kostl_from=cd.get('kostl_from', '').strip(),
        kostl_to=cd.get('kostl_to', '').strip(),
        stort_from=cd.get('stort_from', '').strip(),
        stort_to=cd.get('stort_to', '').strip(),
        adatu_from=cd.get('adatu_from'),
        adatu_to=cd.get('adatu_to'),
        # Fixed values
        afab_srv=cd['afab_srv'],
        afab_pcv=cd['afab_pcv'],
        print_date_stamp=cd.get('print_date_stamp', False),
    )


def _make_renderer(output_format: str):
    """Tao renderer phu hop. ZFV0007 chi co HTML + Excel."""
    if output_format == 'html':
        return HTMLRenderer(TEMPLATE_NAME)
    elif output_format == 'excel':
        return AssetExcelRenderer()
    return None


def _make_response(output, output_format: str, params: AssetParams) -> HttpResponse:
    """Build HTTP response."""
    if output_format == 'html':
        return HttpResponse(output, content_type='text/html; charset=utf-8')
    
    elif output_format == 'excel':
        response = HttpResponse(
            output,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        filename = f"zfv0007_{params.bukrs}_{params.gjahr}{params.month}.xlsx"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        return response
    
    return HttpResponseBadRequest(f"Unknown format: {output_format}")
