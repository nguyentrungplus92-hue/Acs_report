"""
zfv004_client.py - Script mau goi ACS Report API de xuat PDF ZFV004 (Print Document).

Chi dung thu vien chuan Python 3 (khong can pip install). Copy file nay sang may nao cung chay duoc.

API key: lay trong Admin ACS Report -> API Clients. Truyen qua --key hoac bien moi truong ACS_API_KEY.

LUU Y: --output-dir la thu muc TREN MAY SERVER ACS Report (server tu ghi file),
       khong phai thu muc tren may chay script.

Vi du
-----
# 1. In 1 khoang so chung tu
python zfv004_client.py --bukrs V010 --gjahr 2026 --belnr-from 100000600 --belnr-to 100000620 ^
    --output-dir D:\\ACS_PDF\\ZFV004

# 2. In theo ngay hach toan, tach moi ngay 1 file (tranh 1 lan goi qua nhieu chung tu)
python zfv004_client.py --bukrs V010 --gjahr 2026 --budat-from 2026-10-01 --budat-to 2026-10-05 ^
    --blart-from SA --blart-to SA --split-day --output-dir D:\\ACS_PDF\\ZFV004\\2026-10

# 3. Dung trong code Python khac
from zfv004_client import AcsReportClient
client = AcsReportClient("http://10.x.x.x:8013", api_key="...")
result = client.export_pdf("ZFV004", output_dir=r"D:\\ACS_PDF\\ZFV004",
                           params={"bukrs": "V010", "gjahr": 2026, "belnr_from": "100000614"})
print(result["file_path"])
"""
import argparse
import json
import os
import sys
import urllib.error
import urllib.request
from datetime import date, timedelta

DEFAULT_BASE_URL = "http://127.0.0.1:8013"
DEFAULT_TIMEOUT = 900   # giay - SAP + tao PDF chay dong bo, can cho lau


class AcsApiError(Exception):
    """Loi khi goi API (HTTP 4xx/5xx hoac loi mang)."""

    def __init__(self, status, message, payload=None):
        super().__init__(f"[{status}] {message}")
        self.status = status
        self.message = message
        self.payload = payload or {}


class AcsReportClient:
    def __init__(self, base_url, api_key, timeout=DEFAULT_TIMEOUT):
        if not api_key:
            raise ValueError("Thieu API key")
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        self.timeout = timeout

    def _request(self, method, path, body=None):
        url = f"{self.base_url}/api/v1/{path.lstrip('/')}"
        data = json.dumps(body).encode("utf-8") if body is not None else None
        req = urllib.request.Request(url, data=data, method=method)
        req.add_header("X-API-Key", self.api_key)
        req.add_header("Accept", "application/json")
        if data is not None:
            req.add_header("Content-Type", "application/json; charset=utf-8")
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            raw = e.read().decode("utf-8", errors="replace")
            try:
                payload = json.loads(raw)
            except ValueError:
                payload = {"error": raw[:500]}
            raise AcsApiError(e.code, payload.get("error", raw[:500]), payload) from None
        except urllib.error.URLError as e:
            raise AcsApiError(0, f"Khong ket noi duoc {url}: {e.reason}") from None
        except TimeoutError:
            raise AcsApiError(0, f"Het thoi gian cho ({self.timeout}s). "
                                 "Server co the van dang tao file - khong goi lai ngay.") from None

    def list_reports(self):
        """Danh sach report + tham so + gia tri mac dinh."""
        return self._request("GET", "reports/")["reports"]

    def export_pdf(self, report_code, output_dir, params, filename=None, overwrite=True, skip_empty=False):
        """
        Chay report va de server ghi PDF vao output_dir (tren server).
        Tra ve dict: report, skipped, file_path, filename, size, sha256, duration, documents.
        skip_empty=True: neu 0 chung tu thi server khong ghi file, tra ve skipped=True.
        """
        body = {"output_dir": output_dir, "params": params,
                "overwrite": overwrite, "skip_empty": skip_empty}
        if filename:
            body["filename"] = filename
        return self._request("POST", f"reports/{report_code}/pdf/", body)


# ---------------------------------------------------------------------------
# CLI cho ZFV004
# ---------------------------------------------------------------------------

def _parse_date(s):
    return date.fromisoformat(s) if s else None


def _build_params(a):
    params = {"bukrs": a.bukrs, "gjahr": a.gjahr}
    optional = {
        "belnr_from": a.belnr_from, "belnr_to": a.belnr_to,
        "blart_from": a.blart_from, "blart_to": a.blart_to,
        "budat_from": a.budat_from, "budat_to": a.budat_to,
        "cpudt_from": a.cpudt_from, "cpudt_to": a.cpudt_to,
        "usnam_from": a.usnam_from, "usnam_to": a.usnam_to,
        "lines_per_page": a.lines_per_page,
    }
    params.update({k: v for k, v in optional.items() if v not in (None, "")})
    if a.print_date_stamp:
        params["print_date_stamp"] = True
    return params


def _jobs(a):
    """Danh sach (params, filename). --split-day: moi ngay hach toan 1 file."""
    base = _build_params(a)
    if not a.split_day:
        return [(base, a.filename)]

    d_from, d_to = _parse_date(a.budat_from), _parse_date(a.budat_to or a.budat_from)
    if not d_from:
        sys.exit("--split-day can --budat-from (va --budat-to)")
    if d_to < d_from:
        sys.exit("--budat-to phai >= --budat-from")
    jobs = []
    d = d_from
    while d <= d_to:
        p = dict(base, budat_from=d.isoformat(), budat_to=d.isoformat())
        jobs.append((p, f"zfv004_{a.bukrs}_{d:%Y%m%d}.pdf"))
        d += timedelta(days=1)
    return jobs


def _utf8_output():
    """Hien thi dung tieng Viet ca khi output bi chuyen huong ra file / log cua Task Scheduler."""
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            s.reconfigure(encoding="utf-8", errors="replace")


def main(argv=None):
    _utf8_output()
    ap =argparse.ArgumentParser(description="Xuat PDF ZFV004 qua ACS Report API")
    ap.add_argument("--url", default=os.environ.get("ACS_API_URL", DEFAULT_BASE_URL),
                    help=f"Dia chi server (mac dinh ACS_API_URL hoac {DEFAULT_BASE_URL})")
    ap.add_argument("--key", default=os.environ.get("ACS_API_KEY"),
                    help="API key (mac dinh lay bien moi truong ACS_API_KEY)")
    ap.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT)
    ap.add_argument("--output-dir", required=True, help="Thu muc TREN SERVER de luu PDF")
    ap.add_argument("--filename", help="Ten file (bo qua khi --split-day)")
    ap.add_argument("--no-overwrite", action="store_true", help="Bao loi neu file da ton tai")
    ap.add_argument("--split-day", action="store_true",
                    help="Tach theo ngay hach toan: moi ngay 1 lan goi / 1 file "
                         "(ngay khong co chung tu thi bo qua, khong tao file)")
    ap.add_argument("--keep-empty", action="store_true",
                    help="Van tao file PDF khi khong co chung tu nao")

    g = ap.add_argument_group("Tham so ZFV004 (can it nhat 1 bo loc)")
    g.add_argument("--bukrs", required=True, help="Company Code, vd V010")
    g.add_argument("--gjahr", type=int, required=True, help="Nam tai chinh, vd 2026")
    g.add_argument("--belnr-from"); g.add_argument("--belnr-to")
    g.add_argument("--blart-from"); g.add_argument("--blart-to")
    g.add_argument("--budat-from", help="YYYY-MM-DD"); g.add_argument("--budat-to", help="YYYY-MM-DD")
    g.add_argument("--cpudt-from", help="YYYY-MM-DD"); g.add_argument("--cpudt-to", help="YYYY-MM-DD")
    g.add_argument("--usnam-from"); g.add_argument("--usnam-to")
    g.add_argument("--lines-per-page", type=int)
    g.add_argument("--print-date-stamp", action="store_true")
    a = ap.parse_args(argv)

    if not a.key:
        ap.error("Thieu API key: dung --key hoac dat bien moi truong ACS_API_KEY")

    client = AcsReportClient(a.url, a.key, timeout=a.timeout)
    jobs = _jobs(a)
    failed = skipped = 0
    for i, (params, filename) in enumerate(jobs, 1):
        label = f"[{i}/{len(jobs)}]"
        try:
            r = client.export_pdf("ZFV004", a.output_dir, params,
                                  filename=filename, overwrite=not a.no_overwrite,
                                  skip_empty=not a.keep_empty)
            if r.get("skipped"):
                skipped += 1
                day = params.get("budat_from", "") if a.split_day else ""
                print(f"{label} BO QUA {day} - khong co chung tu ({r['duration']}s)")
                continue
            print(f"{label} OK  {r['file_path']}  ({r.get('documents', '?')} chung tu, "
                  f"{r['size']:,} bytes, {r['duration']}s)")
        except AcsApiError as e:
            failed += 1
            print(f"{label} LOI {e}", file=sys.stderr)
            if e.payload.get("fields"):
                for f, msgs in e.payload["fields"].items():
                    print(f"      - {f}: {'; '.join(msgs)}", file=sys.stderr)
            if e.status in (401, 403):      # sai key / IP / thu muc -> dung luon
                break

    print(f"Xong: {len(jobs) - failed - skipped} file, {skipped} bo qua (khong co chung tu), {failed} loi")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
