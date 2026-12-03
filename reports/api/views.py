"""
ACS Report API v1 - cho chuong trinh ben ngoai goi de xuat PDF va luu vao thu muc.

Xac thuc: header  X-API-Key: <key>   (quan ly trong Admin -> API Clients)
Khong ap dung phan quyen theo user / Company Code (UserPermission).

GET  /api/v1/reports/                 Danh sach report + tham so
POST /api/v1/reports/<code>/pdf/      Chay report, ghi PDF vao output_dir tren server

Body POST (JSON):
{
  "output_dir": "D:\\ACS_PDF\\ZFV001",     # bat buoc, duong dan tuyet doi tren server
  "filename":   "bs_v010.pdf",              # tuy chon (mac dinh giong file tai tu web)
  "overwrite":  true,                       # tuy chon, mac dinh true
  "skip_empty": false,                      # tuy chon: true = 0 chung tu thi khong ghi file (ZFV004)
  "params": {"bukrs": "V010", "year": 2026, "month": 11}   # cac truong cua form report
}
Tham so khong gui se lay gia tri mac dinh cua form (giong man hinh selection).
"""
import hashlib
import hmac
import json
import logging
import os
import re
import tempfile
import time

from django.http import JsonResponse
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_GET, require_POST

from reports.core import (
    SAPReportError, ValidationError, AuthorityCheckError, MasterDataNotFoundError,
)
from reports.models import ApiCallLog, ApiClient
from reports.views import zfv0001 as v1, zfv0002 as v2, zfv0003 as v3, zfv0004 as v4, zfv0005 as v5

log = logging.getLogger(__name__)


# -------------------------------------------------------------------
# Registry: tai su dung form / params / renderer / ten file cua view web
# -> PDF giong het file tai tu giao dien web.
# -------------------------------------------------------------------

def _api_user_context(client):
    return {
        'username': f'api:{client.name}',
        'display_name': client.name,
        'is_admin': True,
        'allowed_business_areas': [],   # khong gioi han
    }


REPORTS = {
    'ZFV001': {
        'name': 'Balance Sheet',
        'view': v1,
        'form': v1.BalanceSheetParamsForm,
        'make_report': lambda p, r, c: v1.BalanceSheetReport(params=p, renderer=r, user_context=_api_user_context(c)),
        'build_response': v1._build_response,
    },
    'ZFV002': {
        'name': 'Profit and Loss',
        'view': v2,
        'form': v2.PLParamsForm,
        'make_report': lambda p, r, c: v2.ZFV0002Report(params=p, renderer=r),
        'build_response': v2._make_response,
    },
    'ZFV003': {
        'name': 'Expenses',
        'view': v3,
        'form': v3.ExpensesParamsForm,
        'make_report': lambda p, r, c: v3.ZFV0003Report(params=p, renderer=r),
        'build_response': v3._make_response,
    },
    'ZFV004': {
        'name': 'Print Document',
        'view': v4,
        'form': v4.PrintDocParamsForm,
        'make_report': lambda p, r, c: v4.ZFV0004Report(params=p, renderer=r),
        'build_response': v4._make_response,
    },
    'ZFV005': {
        'name': 'Bankroll',
        'view': v5,
        'form': v5.BankrollParamsForm,
        'make_report': lambda p, r, c: v5.ZFV0005Report(params=p, renderer=r),
        'build_response': v5._make_response,
    },
}


def _normalize_code(code):
    """Chap nhan ZFV001 / zfv001 / ZFV0001 / zfv0001."""
    m = re.fullmatch(r'zfv0*(\d+)', (code or '').strip(), re.IGNORECASE)
    return f'ZFV{int(m.group(1)):03d}' if m else None


# -------------------------------------------------------------------
# Helpers
# -------------------------------------------------------------------

class ApiError(Exception):
    def __init__(self, status, message, **extra):
        super().__init__(message)
        self.status = status
        self.message = message
        self.extra = extra


def _json(data, status=200):
    return JsonResponse(data, status=status, json_dumps_params={'ensure_ascii': False})


def _error(status, message, **extra):
    return _json({'error': message, **extra}, status=status)


def _authenticate(request):
    key = request.headers.get('X-API-Key', '').strip()
    if not key:
        raise ApiError(401, 'Thiếu header X-API-Key')
    client = None
    for c in ApiClient.objects.filter(is_active=True):
        if hmac.compare_digest(c.api_key.encode(), key.encode()):
            client = c
            break
    if client is None:
        raise ApiError(401, 'API key không hợp lệ')
    ip = request.META.get('REMOTE_ADDR', '')
    if not client.ip_allowed(ip):
        log.warning(f"[API] {client.name}: IP {ip} khong duoc phep")
        raise ApiError(403, f'IP {ip} không được phép')
    return client


def _form_defaults(form_cls):
    """Gia tri initial cua form (form da bind se bo qua initial -> phai tu dien)."""
    out = {}
    for name, field in form_cls.base_fields.items():
        val = field.initial
        if callable(val):
            val = val()
        if val is not None:
            out[name] = val
    return out


def _build_form(form_cls, params):
    if not isinstance(params, dict):
        raise ApiError(400, "'params' phải là JSON object")
    data = _form_defaults(form_cls)
    for k, v in params.items():
        if isinstance(v, list):            # vd business_areas: ["0001","0002"] -> "0001,0002"
            v = ','.join(str(x) for x in v)
        data[k] = v
    form = form_cls(data)
    if not form.is_valid():
        errors = {f: [str(e) for e in errs] for f, errs in form.errors.items()}
        raise ApiError(400, 'Tham số không hợp lệ', fields=errors)
    return form


def _is_within(path, root):
    try:
        return os.path.commonpath([os.path.normcase(path), os.path.normcase(root)]) == os.path.normcase(root)
    except ValueError:      # khac o dia
        return False


def _resolve_output_dir(client, output_dir):
    if not isinstance(output_dir, str) or not output_dir.strip():
        raise ApiError(400, "Thiếu 'output_dir'")
    raw = output_dir.strip()
    if not os.path.isabs(raw):
        raise ApiError(400, "'output_dir' phải là đường dẫn tuyệt đối trên server")
    real = os.path.realpath(raw)
    allowed = [os.path.realpath(d) for d in client.get_allowed_output_dirs()]
    if allowed and not any(_is_within(real, root) for root in allowed):
        raise ApiError(403, f"Không được phép ghi vào thư mục: {real}", allowed_output_dirs=allowed)
    return real


def _resolve_filename(requested, default_name):
    if requested is None or requested == '':
        name = default_name
    else:
        if not isinstance(requested, str):
            raise ApiError(400, "'filename' phải là chuỗi")
        name = os.path.basename(requested.replace('\\', '/')).strip()
        name = re.sub(r'[<>:"|?*\x00-\x1f]', '_', name)
        if not name or name in ('.', '..'):
            raise ApiError(400, "'filename' không hợp lệ")
    if not name.lower().endswith('.pdf'):
        name += '.pdf'
    return name


def _default_filename(cfg, params):
    """Lay ten file giong het khi tai PDF tu web (Content-Disposition cua view)."""
    resp = cfg['build_response'](b'', 'pdf', params)
    m = re.search(r'filename="([^"]+)"', resp.get('Content-Disposition', ''))
    return m.group(1) if m else 'report.pdf'


def _document_count(report):
    """So chung tu trong ket qua (vd ZFV004: data.documents). None neu report khong co khai niem nay."""
    docs = getattr(getattr(report.context, 'data', None), 'documents', None)
    return len(docs) if isinstance(docs, list) else None


def _write_atomic(folder, filename, content, overwrite):
    os.makedirs(folder, exist_ok=True)
    target = os.path.join(folder, filename)
    if os.path.exists(target) and not overwrite:
        raise ApiError(409, f'File đã tồn tại: {target}', file_path=target)
    fd, tmp = tempfile.mkstemp(prefix='.acs_', suffix='.tmp', dir=folder)
    try:
        with os.fdopen(fd, 'wb') as f:
            f.write(content)
        os.replace(tmp, target)
    except BaseException:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise
    return target


# -------------------------------------------------------------------
# Endpoints
# -------------------------------------------------------------------

@require_GET
def list_reports(request):
    try:
        _authenticate(request)
    except ApiError as e:
        return _error(e.status, e.message, **e.extra)

    out = []
    for code, cfg in REPORTS.items():
        fields = {}
        for name, f in cfg['form'].base_fields.items():
            initial = f.initial() if callable(f.initial) else f.initial
            fields[name] = {
                'type': type(f).__name__.replace('Field', '').lower(),
                'required': f.required,
                'default': initial.isoformat() if hasattr(initial, 'isoformat') else initial,
                'label': str(f.label or name),
            }
            choices = getattr(f, 'choices', None)
            if choices:
                fields[name]['choices'] = [c[0] for c in choices]
        out.append({'code': code, 'name': cfg['name'], 'params': fields})
    return _json({'reports': out})


@csrf_exempt
@require_POST
def export_pdf(request, code):
    started = time.monotonic()
    ctx = {'client': None, 'report': _normalize_code(code) or str(code)[:20], 'body': None}
    try:
        status, payload = _export_pdf(request, code, ctx, started)
    except ApiError as e:
        status, payload = e.status, {'error': e.message, **e.extra}
    except Exception as e:
        log.exception("[API] Loi khong xac dinh")
        status, payload = 500, {'error': f'Lỗi không xác định: {e}'}
    _save_call_log(request, ctx, status, payload, time.monotonic() - started)
    return _json(payload, status=status)


def _save_call_log(request, ctx, status, payload, duration):
    """Ghi lich su goi API. Loi ghi log khong duoc lam hong ket qua tra ve."""
    try:
        if status >= 400:
            result = ApiCallLog.STATUS_ERROR
        elif payload.get('skipped'):
            result = ApiCallLog.STATUS_SKIPPED
        else:
            result = ApiCallLog.STATUS_SUCCESS
        ApiCallLog.objects.create(
            client=ctx['client'],
            report_code=ctx['report'],
            ip=request.META.get('REMOTE_ADDR', '')[:45],
            request_body=ctx['body'],
            status=result,
            http_status=status,
            message=payload.get('error') or payload.get('reason') or '',
            file_path=payload.get('file_path', '') or '',
            size=payload.get('size'),
            documents=payload.get('documents'),
            duration=round(duration, 2),
        )
    except Exception:
        log.exception("[API] Khong ghi duoc ApiCallLog")


def _export_pdf(request, code, ctx, started):
    client = _authenticate(request)
    ctx['client'] = client

    norm = _normalize_code(code)
    cfg = REPORTS.get(norm)
    if cfg is None:
        raise ApiError(404, f"Report '{code}' không hỗ trợ xuất PDF qua API",
                       supported=list(REPORTS))

    try:
        body = json.loads(request.body or b'{}')
    except (ValueError, UnicodeDecodeError):
        raise ApiError(400, 'Body phải là JSON hợp lệ')
    if not isinstance(body, dict):
        raise ApiError(400, 'Body phải là JSON object')
    ctx['body'] = body

    folder = _resolve_output_dir(client, body.get('output_dir'))
    overwrite = body.get('overwrite', True)
    if not isinstance(overwrite, bool):
        raise ApiError(400, "'overwrite' phải là true/false")
    skip_empty = body.get('skip_empty', False)
    if not isinstance(skip_empty, bool):
        raise ApiError(400, "'skip_empty' phải là true/false")

    form = _build_form(cfg['form'], body.get('params') or {})
    params = cfg['view']._params_from_form(form)
    filename = _resolve_filename(body.get('filename'), _default_filename(cfg, params))
    target = os.path.join(folder, filename)
    if not overwrite and os.path.exists(target):
        raise ApiError(409, f'File đã tồn tại: {target}', file_path=target)
    try:                               # bao loi thu muc truoc khi goi SAP / tao PDF
        os.makedirs(folder, exist_ok=True)
    except OSError as e:
        raise ApiError(400, f'Không tạo/truy cập được thư mục {folder}: {e}')

    renderer = cfg['view']._make_renderer('pdf')
    report = cfg['make_report'](params, renderer, client)
    log.info(f"[API] {client.name} -> {norm} PDF -> {target}")
    try:
        pdf = report.execute()
    except ValidationError as e:
        raise ApiError(400, str(e))
    except AuthorityCheckError as e:
        raise ApiError(403, str(e))
    except MasterDataNotFoundError as e:
        raise ApiError(404, str(e))
    except SAPReportError as e:
        log.exception(f"[API] Loi {norm}")
        raise ApiError(500, f'Lỗi hệ thống: {e}')
    except RuntimeError as e:          # wkhtmltopdf
        log.exception(f"[API] Loi tao PDF {norm}")
        raise ApiError(500, f'Lỗi tạo PDF: {e}')

    doc_count = _document_count(report)
    if skip_empty and doc_count == 0:
        log.info(f"[API] {client.name} -> {norm}: 0 documents, skip (khong ghi file)")
        return 200, {
            'report': norm,
            'skipped': True,
            'reason': 'Không có chứng từ nào thỏa điều kiện, không ghi file',
            'documents': 0,
            'duration': round(time.monotonic() - started, 2),
        }

    try:
        path = _write_atomic(folder, filename, pdf, overwrite)
    except OSError as e:
        log.exception(f"[API] Khong ghi duoc file {target}")
        raise ApiError(500, f'Không ghi được file vào {folder}: {e}')

    result = {
        'report': norm,
        'skipped': False,
        'file_path': path,
        'filename': filename,
        'size': len(pdf),
        'sha256': hashlib.sha256(pdf).hexdigest(),
        'duration': round(time.monotonic() - started, 2),
    }
    if doc_count is not None:
        result['documents'] = doc_count
    return 200, result
