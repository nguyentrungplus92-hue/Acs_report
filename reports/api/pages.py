"""
Trang huong dan API cho tung report (giong trang "API - <task>" cua Auto_SAP):
endpoint, header, tham so, JSON / Python / PowerShell mau, ket qua tra ve va lich su goi API.

URL: /<zfv00x>/api/      (vd /zfv004/api/)
Quyen: can quyen 'view' report do (giong mo report tren web).
"""
import json
import os
from datetime import date

from django.http import FileResponse, Http404
from django.shortcuts import render
from django.utils import timezone

from reports.decorators import require_login, require_report_permission
from reports.models import ApiCallLog
from reports.services import get_user_perm_from_request

from .views import REPORTS, _form_defaults, _normalize_code

MAX_LOGS = 50
CLIENT_SCRIPT = os.path.join(os.path.dirname(__file__), 'client', 'zfv004_client.py')


def _sample_params():
    """Tham so mau cho tung report (nam/thang tinh theo ngay hien tai)."""
    t = date.today()
    return {
        'ZFV001': {'bukrs': 'V010', 'year': t.year, 'month': t.month},
        'ZFV002': {'bukrs': 'V010', 'year': t.year, 'month': t.month},
        'ZFV003': {'bukrs': 'V010', 'year': t.year, 'month': t.month},
        'ZFV004': {'bukrs': 'V010', 'gjahr': t.year,
                   'belnr_from': '100000600', 'belnr_to': '100000620'},
        'ZFV005': {'bukrs': 'V010', 'key_date': t.isoformat()},
    }


REPORT_NOTES = {
    'ZFV001': [
        'Luôn gửi year + month. Không gửi thì lấy tháng lúc server khởi động (có thể sai kỳ).',
        'business_areas: chuỗi "0001,0002" hoặc mảng ["0001","0002"]. Để trống = tất cả.',
    ],
    'ZFV002': [
        'Luôn gửi year + month. Không gửi thì lấy tháng lúc server khởi động (có thể sai kỳ).',
    ],
    'ZFV003': [
        'Luôn gửi year + month. Không gửi thì lấy tháng lúc server khởi động (có thể sai kỳ).',
    ],
    'ZFV004': [
        'BẮT BUỘC ít nhất 1 bộ lọc: belnr (số CT) / blart (loại CT) / budat (ngày HT) / cpudt (ngày nhập) / usnam (user).',
        'Số chứng từ ghi ngắn (100000614) được, hệ thống tự thêm số 0 phía trước. Ngày dạng YYYY-MM-DD.',
        'Tên file mặc định chỉ gồm công ty + năm (zfv0004_V010_2026.pdf) → in chứng từ khác vào cùng thư mục sẽ GHI ĐÈ. Nên gửi "filename".',
        'Nhiều chứng từ (hàng nghìn) tạo PDF rất lâu → nên chia nhỏ (theo ngày: script có --split-day).',
        '"skip_empty": true → không có chứng từ thì không tạo file (trả về skipped = true).',
    ],
    'ZFV005': [
        'BẮT BUỘC key_date (YYYY-MM-DD).',
    ],
}

COMMON_NOTES = [
    'output_dir là thư mục TRÊN MÁY SERVER ACS Report (server tự ghi file), không phải máy gọi API. Thư mục chưa có sẽ được tạo.',
    'Gọi đồng bộ: API chỉ trả kết quả khi PDF đã ghi xong → đặt timeout dài (vài phút). Bị ngắt giữa chừng thì server vẫn chạy và ghi file.',
    'Tham số không gửi sẽ lấy giá trị mặc định của màn hình nhập (cột "Mặc định" ở bảng tham số).',
]

ERROR_CODES = [
    ('200', 'Thành công (hoặc skipped = true khi không có chứng từ và skip_empty = true)'),
    ('400', 'Tham số sai / thiếu bộ lọc / thư mục không tạo được — xem "error" và "fields"'),
    ('401', 'Thiếu hoặc sai X-API-Key'),
    ('403', 'IP không được phép, hoặc output_dir nằm ngoài "Thư mục được phép ghi" của key'),
    ('404', 'Report không hỗ trợ / không có dữ liệu master'),
    ('409', 'File đã tồn tại (khi gửi "overwrite": false)'),
    ('500', 'Lỗi SAP / lỗi tạo PDF / lỗi ghi file'),
]


def _pretty(obj):
    return json.dumps(obj, ensure_ascii=False, indent=2)


def _param_rows(form_cls):
    defaults = _form_defaults(form_cls)
    rows = []
    for name, f in form_cls.base_fields.items():
        d = defaults.get(name)
        if hasattr(d, 'isoformat'):
            d = d.isoformat()
        choices = [str(c[0]) for c in getattr(f, 'choices', []) or []]
        rows.append({
            'name': name,
            'type': type(f).__name__.replace('Field', ''),
            'required': f.required,
            'default': '' if d in (None, '') else d,
            'label': str(f.label or ''),
            'help': str(f.help_text or ''),
            'choices': ', '.join(choices),
        })
    return rows


def _build_samples(code, base, params):
    out_dir = f'C:\\ACS_PDF\\{code}'
    body = {'output_dir': out_dir}
    if code == 'ZFV004':
        body['filename'] = f"zfv004_{params['belnr_from']}-{params['belnr_to']}.pdf"
        body['skip_empty'] = True
    body['params'] = params

    response = {
        'report': code, 'skipped': False,
        'file_path': f"{out_dir}\\{body.get('filename', code.lower() + '_....pdf')}",
        'filename': body.get('filename', code.lower() + '_....pdf'),
        'size': 273136, 'sha256': '76a77401…', 'duration': 2.84,
    }
    if code == 'ZFV004':
        response['documents'] = 21
    error = {'error': 'Tham số không hợp lệ', 'fields': {'month': ['Đảm bảo giá trị này là nhỏ hơn hoặc bằng với 12 .']}}

    py_params = ',\n'.join(f'        "{k}": {json.dumps(v, ensure_ascii=False)}' for k, v in params.items())
    py_extra = ''
    if 'filename' in body:
        py_extra += f'\n    filename="{body["filename"]}",'
    if body.get('skip_empty'):
        py_extra += '\n    skip_empty=True,'
    python = (
        'from zfv004_client import AcsReportClient   # file reports/api/client/zfv004_client.py (nút "Tải script")\n\n'
        f'client = AcsReportClient("{base}", api_key="<API key>")\n'
        'r = client.export_pdf(\n'
        f'    "{code}",\n'
        f'    output_dir=r"{out_dir}",{py_extra}\n'
        '    params={\n'
        f'{py_params},\n'
        '    },\n'
        ')\n'
        'if r["skipped"]:\n'
        '    print("Khong co chung tu, khong tao file")\n'
        'else:\n'
        '    print(r["file_path"], r["size"])'
    )

    cli = ''
    if code == 'ZFV004':
        cli = (
            '# Chạy bằng dòng lệnh (Windows). Đặt key 1 lần:\n'
            '$env:ACS_API_KEY = "<API key>"\n'
            f'$env:ACS_API_URL = "{base}"\n\n'
            '# In 1 khoảng số chứng từ\n'
            f'python zfv004_client.py --bukrs V010 --gjahr {params["gjahr"]} '
            f'--belnr-from {params["belnr_from"]} --belnr-to {params["belnr_to"]} '
            f'--filename {body["filename"]} --output-dir "{out_dir}"\n\n'
            '# In theo ngày hạch toán, mỗi ngày 1 file (ngày không có chứng từ thì bỏ qua)\n'
            f'python zfv004_client.py --bukrs V010 --gjahr {params["gjahr"]} '
            f'--budat-from {params["gjahr"]}-06-24 --budat-to {params["gjahr"]}-06-30 --split-day '
            f'--output-dir "{out_dir}"\n\n'
            '# Xem tất cả tham số\n'
            'python zfv004_client.py -h'
        )

    ps_body = _pretty(body).replace("'", "''")
    powershell = (
        f"$body = @'\n{ps_body}\n'@\n"
        f"Invoke-RestMethod -Method Post -Uri '{base}/api/v1/reports/{code.lower()}/pdf/' `\n"
        "  -Headers @{ 'X-API-Key' = '<API key>' } `\n"
        "  -ContentType 'application/json; charset=utf-8' `\n"
        "  -Body ([Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 900"
    )

    return {
        'json': _pretty(body),
        'python': python,
        'cli': cli,
        'powershell': powershell,
        'response': _pretty(response),
        'error': _pretty(error),
    }


def _log_rows(code):
    rows, data = [], []
    for c in ApiCallLog.objects.filter(report_code=code).select_related('client')[:MAX_LOGS]:
        t = timezone.localtime(c.created_at).strftime('%d/%m/%Y %H:%M:%S')
        body = c.request_body or {}
        rows.append({'log': c, 'time': t})
        data.append({
            'id': c.id,
            'time': t,
            'client': c.client.name if c.client_id else '-',
            'ip': c.ip,
            'status': c.status,
            'statusText': c.get_status_display(),
            'http': c.http_status,
            'message': c.message,
            'file': c.file_path,
            'size': c.size,
            'documents': c.documents,
            'duration': c.duration,
            'params': _pretty(body.get('params', {})) if isinstance(body, dict) else '',
            'body': _pretty(body) if body else '',
        })
    return rows, data


def api_doc_view(request, code):
    norm = _normalize_code(code)
    if norm not in REPORTS:
        raise Http404(f'Report {code} chưa hỗ trợ API')

    @require_report_permission(norm, action='view')
    def _inner(req):
        return _render_doc(req, norm)

    return _inner(request)


def _render_doc(request, code):
    cfg = REPORTS[code]
    base = f'{request.scheme}://{request.get_host()}'
    params = _sample_params()[code]
    logs, logs_data = _log_rows(code)
    return render(request, 'reports/api/api_doc.html', {
        'username': request.user_perm.username,
        'user_perm': request.user_perm,
        'report': request.report_config,
        'code': code,
        'code_lower': code.lower(),
        'base': base,
        'param_rows': _param_rows(cfg['form']),
        'samples': _build_samples(code, base, params),
        'notes': REPORT_NOTES.get(code, []) + COMMON_NOTES,
        'error_codes': ERROR_CODES,
        'other_reports': [c for c in REPORTS if c != code],
        'logs': logs,
        'logs_data': logs_data,
        'max_logs': MAX_LOGS,
    })


@require_login
def download_client_script(request):
    """Tai file script Python mau (zfv004_client.py)."""
    return FileResponse(open(CLIENT_SCRIPT, 'rb'), as_attachment=True,
                        filename='zfv004_client.py', content_type='text/x-python')
