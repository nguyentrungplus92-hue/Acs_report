"""
=============================================================================
  SAP RFC CLIENT - Kết nối SAP qua pyrfc + RFC_READ_TABLE
=============================================================================

File này port từ 3 files SAP cũ của team, thích ứng cho ACS Reports (FI module).

Cấu trúc:
  1. CONFIG              - ECC/HANA credentials từ Django settings
  2. WHERE BUILDER       - Xây dựng OPTIONS cho RFC_READ_TABLE
  3. SAP CLIENT          - Kết nối + read_table() với auto batch fields
  4. FIELD DEFINITIONS   - Fields cho T001, T011, ADRC, TGSB, T247, GLT0, CEPC, GLPCT, SKAT
  5. HIGH-LEVEL QUERIES  - get_company_info, get_glt0_data, ...
  6. P&L QUERIES         - get_cepc_data, get_glpct_data (cho ZRFV0002)
  7. EXPENSES QUERIES    - get_t011_info, get_skat_data (cho ZRFV0003)
  8. PRINT DOC QUERIES   - get_bkpf/bseg/t003t/kna1/lfa1/anla_data (cho ZRFV0004)

Dùng RFC_READ_TABLE standard - hoạt động giống nhau ECC6 + S/4HANA.
=============================================================================
"""
from __future__ import annotations

import copy
import logging
import time
from contextlib import contextmanager
from decimal import Decimal, InvalidOperation

from django.conf import settings


log = logging.getLogger(__name__)


# =============================================================================
# 1. CONFIG
# =============================================================================

def get_sap_config() -> dict:
    """Lấy SAP connection config từ Django settings."""
    config = getattr(settings, 'SAP_CONFIG', None)
    if not config:
        raise RuntimeError(
            "Chưa cấu hình SAP_CONFIG trong settings.py. "
            "Xem docstring SAPClient để biết cách config."
        )
    
    system = getattr(settings, 'SAP_SYSTEM', 'ECC').upper()
    if system not in config:
        raise RuntimeError(f"SAP_SYSTEM '{system}' không có trong SAP_CONFIG")
    
    return config[system]


# =============================================================================
# 2. WHERE CONDITION BUILDER
# =============================================================================

class WhereConditionBuilder:
    """
    Build WHERE conditions cho RFC_READ_TABLE.
    
    Usage:
        builder = WhereConditionBuilder()
        cond_bukrs = builder.eq('BUKRS', ['V010'])
        cond_year = builder.eq('RYEAR', ['2024'])
        options = builder.merge([cond_bukrs, cond_year])
    """
    
    FIELD_KEY = 'TEXT'

    @staticmethod
    def _escape(value: str) -> str:
        """Escape single quote: O'Neil → O''Neil."""
        return str(value).replace("'", "''")

    def eq(self, column: str, values: list[str]) -> list[dict]:
        """Build điều kiện `column = value1 OR column = value2 OR ...`."""
        if not values:
            return []
        
        escaped = [self._escape(v) for v in values]
        result = []
        n = len(escaped)
        
        for i, val in enumerate(escaped):
            if i == 0 and n == 1:
                result.append({self.FIELD_KEY: f"( {column} = '{val}' )"})
            elif i == 0:
                result.append({self.FIELD_KEY: f"( {column} = '{val}' "})
            elif i == n - 1:
                result.append({self.FIELD_KEY: f" OR {column} = '{val}' )"})
            else:
                result.append({self.FIELD_KEY: f" OR {column} = '{val}' "})
        
        return result

    def compare(self, column: str, operator: str, value: str) -> list[dict]:
        """Build điều kiện đơn với operator tùy chọn."""
        valid_ops = {'=', '<>', '<', '>', '<=', '>=', 'LIKE'}
        if operator not in valid_ops:
            raise ValueError(f"Operator phải là {valid_ops}")
        
        escaped = self._escape(value)
        return [{self.FIELD_KEY: f"( {column} {operator} '{escaped}' )"}]

    def merge(self, lists_of_conditions: list[list[dict]]) -> list[dict]:
        """Merge nhiều WHERE conditions bằng `and`."""
        merged = []
        has_data_before = False
        
        for cond_list in lists_of_conditions:
            if not cond_list:
                continue
            
            cond_list = copy.deepcopy(cond_list)
            
            if has_data_before:
                cond_list[0][self.FIELD_KEY] = ' and ' + cond_list[0][self.FIELD_KEY]
            
            merged.extend(cond_list)
            has_data_before = True
        
        return merged


# =============================================================================
# 3. SAP CLIENT
# =============================================================================

DEFAULT_BATCH_SIZE = 15
DEFAULT_DELIMITER = '|'


class SAPClient:
    """
    Client kết nối SAP qua pyrfc.
    
    Usage:
        with SAPClient() as sap:
            rows = sap.read_table('T001', ['BUKRS', 'WAERS'], where=where)
    """
    
    def __init__(
        self,
        batch_size: int | None = None,
        delimiter: str = DEFAULT_DELIMITER,
    ):
        self.config = get_sap_config()
        self.batch_size = batch_size or self.config.get('BATCH_SIZE', DEFAULT_BATCH_SIZE)
        self.delimiter = delimiter
        self._conn = None

    def connect(self):
        """Tạo RFC connection. Lazy - chỉ mở khi cần."""
        if self._conn is not None:
            return
        
        try:
            from pyrfc import Connection
        except ImportError as e:
            raise ImportError(
                "Cần cài pyrfc + SAP NetWeaver RFC SDK. "
                "Xem: https://github.com/SAP/PyRFC"
            ) from e
        
        log.info(f"Connecting to SAP {self.config['ASHOST']} (client {self.config['CLIENT']})")
        self._conn = Connection(
            ashost=self.config['ASHOST'],
            sysnr=self.config['SYSNR'],
            client=self.config['CLIENT'],
            user=self.config['USER'],
            passwd=self.config['PASSWD'],
        )

    def close(self):
        """Đóng RFC connection."""
        if self._conn is not None:
            try:
                self._conn.close()
            except Exception as e:
                log.warning(f"Error closing SAP connection: {e}")
            self._conn = None

    def __enter__(self):
        self.connect()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()

    def _chunk_list(self, lst: list):
        """Chia list thành batches ≤ batch_size."""
        for i in range(0, len(lst), self.batch_size):
            yield lst[i:i + self.batch_size]

    def _parse_data(self, data_rows: list, field_names: list) -> list[dict]:
        """Parse RFC_READ_TABLE DATA response."""
        parsed = []
        for row in data_rows:
            values = row['WA'].split(self.delimiter)
            record = {
                field_names[i]: values[i].strip() if i < len(values) else ''
                for i in range(len(field_names))
            }
            parsed.append(record)
        return parsed

    def read_table(
        self,
        query_table: str,
        fields: list[str],
        where: list[dict] | None = None,
        max_rows: int = 0,
    ) -> list[dict]:
        """
        Đọc dữ liệu từ bảng SAP.
        
        Tự động batch fields nếu > batch_size để tránh overflow 512 chars.
        """
        if self._conn is None:
            self.connect()
        
        start = time.time()
        all_data = None
        all_fields = []
        
        for field_chunk in self._chunk_list(fields):
            field_list = [{'FIELDNAME': f} for f in field_chunk]
            
            result = self._conn.call(
                'RFC_READ_TABLE',
                QUERY_TABLE=query_table,
                DELIMITER=self.delimiter,
                FIELDS=field_list,
                OPTIONS=where or [],
                ROWCOUNT=max_rows,
            )
            
            data_chunk = result['DATA']
            
            if all_data is None:
                all_data = data_chunk
                all_fields = list(field_chunk)
            else:
                for i in range(len(all_data)):
                    all_data[i]['WA'] += self.delimiter + data_chunk[i]['WA']
                all_fields.extend(field_chunk)
        
        rows = self._parse_data(all_data or [], all_fields)
        
        elapsed = time.time() - start
        log.info(
            f"SAP read_table({query_table}): {len(rows)} rows, "
            f"{len(fields)} fields in {elapsed:.2f}s"
        )
        return rows


# =============================================================================
# 4. FIELD DEFINITIONS (cho FI module)
# =============================================================================

# T001 - Company Codes
T001_FIELDS = ['BUKRS', 'BUTXT', 'WAERS', 'ADRNR']

# ADRC - Addresses
ADRC_FIELDS = ['ADDRNUMBER', 'DATE_FROM', 'NATION', 'NAME1', 'NAME2']

# T011 - Financial Statement Versions (basic)
T011_FIELDS = ['VERSN', 'ERGAK']

# T011 - Financial Statement Versions (extended - co them KTOPL cho ZRFV0003)
T011_EXTENDED_FIELDS = ['VERSN', 'KTOPL', 'ERGAK']

# FAGL_011ZC - Account intervals
FAGL_011ZC_FIELDS = [
    'VERSN', 'ERGSL', 'KTOPL', 'VONKT', 'BISKT',
    'XSOLL', 'XHABN', 'XVERD',
]

# FAGL_011PC - Position Catalog (hierarchy)
FAGL_011PC_FIELDS = [
    'VERSN', 'ID', 'TYPE', 'ERGSL', 'PARENT', 'CHILD', 'NEXTN',
    'STUFE', 'SUMME', 'SIGN',
]

# FAGL_011QT - Position texts
FAGL_011QT_FIELDS_CANDIDATES = [
    ['VERSN', 'ERGSL', 'SPRAS', 'TXT45'],
    ['VERSN', 'ERGSL', 'SPRAS', 'ERGSLT'],
    ['VERSN', 'ERGSL', 'SPRAS', 'TXT50'],
]
FAGL_011QT_FIELDS = FAGL_011QT_FIELDS_CANDIDATES[0]
FAGL_011QT_TEXT_FIELD = 'TXT45'

# TGSB - Business Areas
TGSB_FIELDS = ['GSBER']

# T247 - Month names
T247_FIELDS = ['SPRAS', 'MNR', 'LTX']

# GLT0 - G/L account transaction figures
GLT0_KEY_FIELDS = [
    'RLDNR', 'RRCTY', 'RVERS', 'BUKRS', 'RYEAR',
    'RACCT', 'RBUSA', 'RTCUR', 'DRCRK', 'RPMAX',
]
GLT0_AMOUNT_FIELDS = [
    'HSLVT',
    'HSL01', 'HSL02', 'HSL03', 'HSL04', 'HSL05', 'HSL06',
    'HSL07', 'HSL08', 'HSL09', 'HSL10', 'HSL11', 'HSL12',
    'HSL13', 'HSL14', 'HSL15', 'HSL16',
]
GLT0_FIELDS = GLT0_KEY_FIELDS + GLT0_AMOUNT_FIELDS

# CEPC - Profit Center Master Data
CEPC_FIELDS = ['PRCTR', 'DATBI', 'KOKRS']

# GLPCT - EC-PCA: Totals Table
GLPCT_KEY_FIELDS = [
    'RLDNR', 'RRCTY', 'RVERS', 'RYEAR',
    'RPRCTR', 'RBUKRS', 'KOKRS', 'RACCT', 'STAGR',
]
GLPCT_AMOUNT_FIELDS = [
    'MSL01', 'MSL02', 'MSL03', 'MSL04', 'MSL05', 'MSL06',
    'MSL07', 'MSL08', 'MSL09', 'MSL10', 'MSL11', 'MSL12',
]
GLPCT_FIELDS = GLPCT_KEY_FIELDS + GLPCT_AMOUNT_FIELDS

# SKAT - G/L Account Master Record (Chart of Accounts: Description)
SKAT_FIELDS = ['SPRAS', 'KTOPL', 'SAKNR', 'TXT50']

# BKPF - Accounting Document Header (cho ZRFV0004)
BKPF_FIELDS = [
    'BUKRS', 'BELNR', 'GJAHR',
    'BLART', 'BLDAT', 'BUDAT', 'CPUDT',
    'USNAM', 'WAERS', 'KURSF', 'BSTAT',
]

# BSEG - Accounting Document Segment / Item (cho ZRFV0004)
BSEG_FIELDS = [
    'BUKRS', 'BELNR', 'GJAHR', 'BUZEI',
    'KOART', 'SHKZG', 'HKONT',
    'KUNNR', 'LIFNR', 'ANLN1', 'ANLN2',
    'KOSTL', 'SGTXT',
    'WRBTR', 'DMBTR',
]

# T003T - Document Type Texts (cho ZRFV0004)
T003T_FIELDS = ['SPRAS', 'BLART', 'LTEXT']

# KNA1 - Customer Master (cho ZRFV0004 - lay ADRNR)
KNA1_FIELDS = ['KUNNR', 'ADRNR']

# LFA1 - Vendor Master (cho ZRFV0004 - lay ADRNR)
LFA1_FIELDS = ['LIFNR', 'ADRNR']

# ANLA - Asset Master (cho ZRFV0004 - lay TXT50)
ANLA_FIELDS = ['BUKRS', 'ANLN1', 'ANLN2', 'TXT50']


# =============================================================================
# 5. HIGH-LEVEL QUERIES (Balance Sheet)
# =============================================================================

def _parse_decimal(value: str) -> Decimal:
    """
    Parse SAP amount string → Decimal.
    
    Handles:
    - Empty string → 0
    - Trailing minus: '1234.56-' → -1234.56
    - EU format: '1.234,56' → 1234.56 (comma decimal)
    - US format: '1,234.56' → 1234.56 (comma thousand)
    - SAP overflow: '*8.98000-' → tu dong strip '*' va parse phan con lai
      (SAP fill '*' khi value vuot qua field width - du lieu thuc te van con o digits)
    """
    if not value or value.strip() == '':
        return Decimal('0')
    
    v = value.strip()
    
    # Handle trailing minus first
    negative = v.endswith('-')
    if negative:
        v = v[:-1].strip()
    
    # Handle SAP overflow indicator: '*' o dau hoac giua
    # Vd: '*8.98000', '**12345.67', '***'
    # Khi RFC_READ_TABLE field qua nho de chua so → SAP truncate va fill '*'
    # Solution: strip '*' va dung phan con lai (khong chinh xac 100% nhung tot hon 0)
    if '*' in v:
        # Loai bo tat ca '*' va parse phan con lai
        v = v.replace('*', '').strip()
        if not v or v == '.':
            log.warning(f"SAP overflow value, no digits to parse: '{value}'")
            return Decimal('0')
    
    # EU/US format
    if ',' in v and '.' in v:
        if v.rfind(',') > v.rfind('.'):
            v = v.replace('.', '').replace(',', '.')
        else:
            v = v.replace(',', '')
    elif ',' in v:
        v = v.replace(',', '.')
    
    try:
        result = Decimal(v)
        return -result if negative else result
    except InvalidOperation:
        log.warning(f"Cannot parse decimal: '{value}'")
        return Decimal('0')


def _select_options_filter(value: str, low: str, high: str) -> bool:
    """
    Helper: kiem tra `value` co thoa man SAP SELECT-OPTIONS [low..high] khong.
    
    Tra ve True neu value PASS filter (giu lai).
    Tra ve False neu value FAIL filter (loai bo).
    
    Logic SAP SELECT-OPTIONS (giong WHERE field IN so_field):
        - low='', high=''       → no filter, pass all
        - low='X', high=''      → exact match: value == 'X' (single value)
        - low='', high='Y'      → exact match: value == 'Y' (single value)
        - low='X', high='X'     → exact match: value == 'X'
        - low='X', high='Y'     → range: X <= value <= Y
    
    Vi du:
        _select_options_filter('SA', 'SA', '')   → True   (SA pass)
        _select_options_filter('SB', 'SA', '')   → False  (SB FAIL - SAP behavior)
        _select_options_filter('SA', 'KR', 'SB') → True   (range pass)
    """
    low = (low or '').strip()
    high = (high or '').strip()
    value = (value or '').strip()
    
    # No filter applied
    if not low and not high:
        return True
    
    # Single value (exact match) - SAP SELECT-OPTIONS behavior
    if low and not high:
        return value == low
    if high and not low:
        return value == high
    if low == high:
        return value == low
    
    # Range filter
    return low <= value <= high


# -----------------------------------------------------------------------------
# Company Info (T001 + ADRC)
# -----------------------------------------------------------------------------

def get_company_info(sap: SAPClient, bukrs: str) -> dict | None:
    """Lấy thông tin công ty từ T001 + ADRC."""
    builder = WhereConditionBuilder()
    
    where = builder.eq('BUKRS', [bukrs])
    t001_rows = sap.read_table('T001', T001_FIELDS, where=where)
    
    if not t001_rows:
        return None
    
    t001 = t001_rows[0]
    company_name = t001['BUTXT']
    
    if t001['ADRNR']:
        adrc_where = builder.eq('ADDRNUMBER', [t001['ADRNR']])
        adrc_rows = sap.read_table('ADRC', ADRC_FIELDS, where=adrc_where)
        
        if adrc_rows:
            adrc_rows.sort(key=lambda r: r['DATE_FROM'], reverse=True)
            name1 = adrc_rows[0]['NAME1']
            if name1:
                company_name = name1
    
    return {
        'bukrs': t001['BUKRS'],
        'waers': t001['WAERS'],
        'name': company_name,
    }


# -----------------------------------------------------------------------------
# Financial Statement Version
# -----------------------------------------------------------------------------

def get_fs_version_info(sap: SAPClient, versn: str) -> dict | None:
    """Lấy T011 record (basic - chi co VERSN + ERGAK)."""
    builder = WhereConditionBuilder()
    where = builder.eq('VERSN', [versn])
    rows = sap.read_table('T011', T011_FIELDS, where=where)

    if not rows:
        return None

    return {
        'versn': rows[0]['VERSN'],
        'ergak': rows[0]['ERGAK'],
    }


def get_fs_version_tree(sap: SAPClient, versn: str, spras: str = 'E') -> list[dict]:
    """Đọc cây FS Version từ SAP."""
    builder = WhereConditionBuilder()
    where = builder.eq('VERSN', [versn])

    pc_rows = sap.read_table('FAGL_011PC', FAGL_011PC_FIELDS, where=where)
    if not pc_rows:
        raise ValueError(f"FS Version '{versn}' không tồn tại trong FAGL_011PC")

    zc_rows = sap.read_table('FAGL_011ZC', FAGL_011ZC_FIELDS, where=where)
    
    intervals_by_ergsl: dict[str, list] = {}
    for zc in zc_rows:
        intervals_by_ergsl.setdefault(zc['ERGSL'], []).append({
            'from': zc['VONKT'].strip(),
            'to': zc['BISKT'].strip(),
            'debit': zc['XSOLL'] == 'X',
            'credit': zc['XHABN'] == 'X',
            'group_balance': zc['XVERD'] == 'X',
        })

    try:
        texts_by_ergsl = _get_fs_version_texts(sap, versn, spras)
    except Exception as e:
        log.warning(f"FAGL_011QT loading failed (skip): {e}")
        texts_by_ergsl = {}

    result = []
    for pc in pc_rows:
        ergsl = pc['ERGSL'].strip()
        result.append({
            'versn': pc['VERSN'],
            'node_id': int(pc['ID']) if pc['ID'] else 0,
            'parent_id': int(pc['PARENT']) if pc['PARENT'] else 0,
            'child_id': int(pc['CHILD']) if pc['CHILD'] else 0,
            'next_id': int(pc['NEXTN']) if pc['NEXTN'] else 0,
            'tlevel': int(pc['STUFE']) if pc['STUFE'] else 0,
            'node_type': pc['TYPE'].strip(),
            'ergsl': ergsl,
            'text': texts_by_ergsl.get(ergsl, ''),
            'is_summable': pc['SUMME'] in ('X', '+', '-'),
            'sign_flip': pc['SIGN'] == 'X',
            'account_intervals': intervals_by_ergsl.get(ergsl, []),
        })

    result.sort(key=lambda x: x['node_id'])
    return result


def _get_fs_version_texts(sap: SAPClient, versn: str, spras: str) -> dict:
    """Đọc texts từ FAGL_011QT theo language."""
    text_field_candidates = ['TXT45', 'ERGSLT', 'TXT50']
    languages_to_try = list(dict.fromkeys([spras, 'E']))
    
    for text_field in text_field_candidates:
        fields = ['VERSN', 'ERGSL', 'SPRAS', text_field]
        
        for lang in languages_to_try:
            try:
                builder = WhereConditionBuilder()
                where_versn = builder.eq('VERSN', [versn])
                where_spras = builder.eq('SPRAS', [lang])
                where = builder.merge([where_versn, where_spras])
                
                qt_rows = sap.read_table('FAGL_011QT', fields, where=where)
                
                if qt_rows:
                    result = {}
                    for r in qt_rows:
                        ergsl = r['ERGSL'].strip()
                        text = r.get(text_field, '').strip()
                        if ergsl and text and ergsl not in result:
                            result[ergsl] = text
                    
                    if result:
                        log.info(
                            f"FAGL_011QT: {len(result)} texts "
                            f"(field={text_field}, lang={lang})"
                        )
                        return result
            except Exception as e:
                err_msg = str(e)[:100]
                if 'FIELD_NOT_VALID' in str(e):
                    log.debug(f"FAGL_011QT field {text_field} không tồn tại")
                    break
                log.debug(f"FAGL_011QT lookup failed: {err_msg}")
                continue
    
    log.warning(
        f"FAGL_011QT: không load được text cho version {versn}. "
        f"Đã thử fields: {text_field_candidates}"
    )
    return {}


# -----------------------------------------------------------------------------
# GLT0 - Transaction figures
# -----------------------------------------------------------------------------

def get_glt0_data(
    sap: SAPClient,
    bukrs: str,
    fiscal_year: int,
    rldnr: str = '00',
    rrcty: str = '0',
    rvers: str = '001',
    rpmax: str = '016',
    business_areas: list[str] | None = None,
    currency: str = '',
) -> list[dict]:
    """
    Lấy GLT0 data cho 1 company + năm tài chính.
    
    Args:
        currency: Filter theo RTCUR (transaction currency, vd 'USD').
                  Empty string = lay het (van con co the trung lap nhieu currency).
    """
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('RLDNR', [rldnr]),
        builder.eq('RRCTY', [rrcty]),
        builder.eq('RVERS', [rvers]),
        builder.eq('BUKRS', [bukrs]),
        builder.eq('RYEAR', [str(fiscal_year)]),
        builder.eq('RPMAX', [rpmax]),
    ]
    if business_areas:
        conditions.append(builder.eq('RBUSA', business_areas))
    if currency:
        conditions.append(builder.eq('RTCUR', [currency]))
    
    where = builder.merge(conditions)
    
    raw_rows = sap.read_table('GLT0', GLT0_FIELDS, where=where)
    
    for row in raw_rows:
        for field in GLT0_AMOUNT_FIELDS:
            row[field] = _parse_decimal(row.get(field, ''))
    
    return raw_rows


def compute_account_balance(
    glt0_rows: list[dict],
    account: str,
    through_period: int,
) -> tuple[Decimal, Decimal]:
    """
    Tính số dư đầu kỳ + cuối kỳ cho 1 account.
    """
    beginning = Decimal('0')
    closing = Decimal('0')
    
    for row in glt0_rows:
        if row['RACCT'] != account:
            continue
        
        hslvt = row.get('HSLVT', Decimal('0'))
        beginning += hslvt
        
        period_sum = Decimal('0')
        for p in range(1, through_period + 1):
            period_sum += row.get(f'HSL{p:02d}', Decimal('0'))
        
        closing += hslvt + period_sum
    
    return beginning, closing


# =============================================================================
# 6. P&L QUERIES (cho ZRFV0002 - Profit and Loss Report)
# =============================================================================
#
# Cac queries:
#   - get_cepc_data()    - Profit Center Master Data (CEPC)
#   - get_glpct_data()   - EC-PCA Totals Table (GLPCT)
#
# =============================================================================


def get_cepc_data(sap: SAPClient, kokrs: str) -> list[dict]:
    """
    Lay danh sach Profit Center cho 1 Controlling Area.
    
    Tuong duong SELECT_CEPC_RTN trong ABAP ZRFV0002:
        SELECT PRCTR DATBI KOKRS FROM CEPC WHERE KOKRS = PA-BUKRS.
        SORT CEPC_TAB BY KOKRS PRCTR DATBI.
        DELETE ADJACENT DUPLICATES COMPARING KOKRS PRCTR.
    
    Note: Code ABAP goc dung BUKRS lam KOKRS (filter theo KOKRS = PA-BUKRS).
    Caller can truyen kokrs phu hop voi setup cua minh.
    """
    builder = WhereConditionBuilder()
    where = builder.eq('KOKRS', [kokrs])
    
    rows = sap.read_table('CEPC', CEPC_FIELDS, where=where)
    
    # Sort + dedupe theo (KOKRS, PRCTR)
    rows.sort(key=lambda r: (r['KOKRS'], r['PRCTR'], r.get('DATBI', '')))
    
    seen = set()
    deduped = []
    for r in rows:
        key = (r['KOKRS'], r['PRCTR'])
        if key not in seen:
            seen.add(key)
            deduped.append(r)
    
    return deduped


def get_glpct_data(
    sap: SAPClient,
    bukrs: str,
    fiscal_year: int,
    profit_centers: list[str],
    rldnr: str = '8A',
    rrcty: str = '0',
    rvers: str = '000',
    stagr: str = 'A000',
) -> list[dict]:
    """
    Lay GLPCT data cho 1 company + nam tai chinh + danh sach Profit Center.
    
    Tuong duong SELECT_GLPCT_RTN trong ABAP ZRFV0002:
        SELECT ... FROM GLPCT
            FOR ALL ENTRIES IN CEPC_TAB
            WHERE KOKRS  = CEPC_TAB-KOKRS
            AND   RYEAR  = WKG-GJAHR
            AND   RPRCTR = CEPC_TAB-PRCTR
            AND   RVERS  = PA-RV000      ('000')
            AND   RACCT  = SPACE
            AND   RLDNR  = PA-RLD8A      ('8A')
            AND   RRCTY  = PA-RRCT0      ('0')
            AND   STAGR  = PA-STAGR.     ('A000')
    """
    if not profit_centers:
        return []
    
    builder = WhereConditionBuilder()
    
    base_conditions = [
        builder.eq('KOKRS', [bukrs]),
        builder.eq('RYEAR', [str(fiscal_year)]),
        builder.eq('RVERS', [rvers]),
        builder.eq('RLDNR', [rldnr]),
        builder.eq('RRCTY', [rrcty]),
        builder.eq('STAGR', [stagr]),
    ]
    
    BATCH_PRCTR = 30
    
    if len(profit_centers) <= BATCH_PRCTR:
        conditions = base_conditions + [builder.eq('RPRCTR', profit_centers)]
        where = builder.merge(conditions)
        raw_rows = sap.read_table('GLPCT', GLPCT_FIELDS, where=where)
    else:
        raw_rows = []
        for i in range(0, len(profit_centers), BATCH_PRCTR):
            batch = profit_centers[i:i + BATCH_PRCTR]
            conditions = base_conditions + [builder.eq('RPRCTR', batch)]
            where = builder.merge(conditions)
            chunk_rows = sap.read_table('GLPCT', GLPCT_FIELDS, where=where)
            raw_rows.extend(chunk_rows)
        log.info(
            f"GLPCT batched: {len(profit_centers)} profit centers "
            f"in {(len(profit_centers) + BATCH_PRCTR - 1) // BATCH_PRCTR} batches, "
            f"total {len(raw_rows)} rows"
        )
    
    # Filter Python-side: RACCT phai blank (giong ABAP "WHERE RACCT = SPACE")
    raw_rows = [r for r in raw_rows if not r.get('RACCT', '').strip()]
    
    # Filter RBUKRS = bukrs (giong CHECK GLPCT_REC-RBUKRS = PAR-BUKRS)
    raw_rows = [r for r in raw_rows if r.get('RBUKRS', '').strip() == bukrs]
    
    # Parse amounts string → Decimal
    for row in raw_rows:
        for field in GLPCT_AMOUNT_FIELDS:
            row[field] = _parse_decimal(row.get(field, ''))
    
    return raw_rows


# =============================================================================
# 7. EXPENSES QUERIES (cho ZRFV0003 - Expenses List Report)
# =============================================================================
#
# Cac queries:
#   - get_t011_info()    - T011 voi KTOPL (Chart of Accounts)
#   - get_skat_data()    - SKAT (G/L Account long text TXT50)
#
# =============================================================================


def get_t011_info(sap: SAPClient, versn: str) -> dict | None:
    """
    Lay info chi tiet cua 1 FS Version, bao gom Chart of Accounts (KTOPL).
    
    Tuong duong SELECT_T011_RTN trong ABAP ZRFV0003:
        SELECT SINGLE KTOPL ERGAK 
        FROM T011 WHERE VERSN = PA-VERSN.
    
    Args:
        sap: SAPClient instance
        versn: FS Version code (vd 'PCV2')
    
    Returns:
        {'versn': 'PCV2', 'ktopl': 'V001', 'ergak': '...'} hoac None
    """
    builder = WhereConditionBuilder()
    where = builder.eq('VERSN', [versn])
    rows = sap.read_table('T011', T011_EXTENDED_FIELDS, where=where)
    
    if not rows:
        return None
    
    row = rows[0]
    return {
        'versn': row.get('VERSN', '').strip(),
        'ktopl': row.get('KTOPL', '').strip(),
        'ergak': row.get('ERGAK', '').strip(),
    }


def get_skat_data(
    sap: SAPClient,
    ktopl: str,
    accounts: list[str],
    spras: str = 'E',
) -> list[dict]:
    """
    Lay G/L Account long text (TXT50) cho list accounts.
    
    Tuong duong GET_SKAT_TXT50_RTN trong ABAP nhung gop nhieu account
    thanh 1 query de optimize:
        SELECT SINGLE TXT50 FROM SKAT
        WHERE SPRAS = SY-LANGU
        AND   KTOPL = T011_REC-KTOPL
        AND   SAKNR = PAR-SAKNR.
    
    Args:
        sap: SAPClient instance
        ktopl: Chart of Accounts
        accounts: List G/L Account numbers
        spras: Language code (default 'E')
    
    Returns:
        List[dict] voi keys: SPRAS, KTOPL, SAKNR, TXT50
    """
    if not accounts or not ktopl:
        return []
    
    builder = WhereConditionBuilder()
    
    base_conditions = [
        builder.eq('SPRAS', [spras]),
        builder.eq('KTOPL', [ktopl]),
    ]
    
    # Batch SAKNR de tranh vuot 512 chars trong OPTIONS
    # Moi SAKNR ~10 chars + delimiter
    BATCH_ACCOUNTS = 30
    
    if len(accounts) <= BATCH_ACCOUNTS:
        conditions = base_conditions + [builder.eq('SAKNR', accounts)]
        where = builder.merge(conditions)
        return sap.read_table('SKAT', SKAT_FIELDS, where=where)
    else:
        # Batch
        all_rows = []
        for i in range(0, len(accounts), BATCH_ACCOUNTS):
            batch = accounts[i:i + BATCH_ACCOUNTS]
            conditions = base_conditions + [builder.eq('SAKNR', batch)]
            where = builder.merge(conditions)
            chunk_rows = sap.read_table('SKAT', SKAT_FIELDS, where=where)
            all_rows.extend(chunk_rows)
        log.info(
            f"SKAT batched: {len(accounts)} accounts in "
            f"{(len(accounts) + BATCH_ACCOUNTS - 1) // BATCH_ACCOUNTS} batches, "
            f"got {len(all_rows)} rows"
        )
        return all_rows


def get_skat_accounts_in_ranges(
    sap: SAPClient,
    ktopl: str,
    ranges: list[tuple[str, str]],
    spras: str = 'E',
) -> dict[str, str]:
    """
    Lay TAT CA accounts (cung TXT50) trong CoA thuoc cac ranges.
    
    Dung cho ZFV0003 de liet ke day du accounts trong report (ke ca accounts
    KHONG co transaction). Logic giong NODE_READ_RTN trong ABAP - SAP system
    tu dong expand range thanh list accounts khi process FS Version.
    
    Args:
        sap: SAPClient instance
        ktopl: Chart of Accounts
        ranges: List of (from, to) tuples. Vd [('6220000000', '6220990000'), ...]
        spras: Language code
    
    Returns:
        dict {saknr: txt50} - tat ca accounts thuoc bat ky range nao
    
    Note: Dung WhereConditionBuilder.compare voi BETWEEN-style:
        ( SAKNR >= 'X' AND SAKNR <= 'Y' )
    Voi nhieu ranges, dung OR de combine.
    """
    if not ranges or not ktopl:
        return {}
    
    builder = WhereConditionBuilder()
    
    base_conditions = [
        builder.eq('SPRAS', [spras]),
        builder.eq('KTOPL', [ktopl]),
    ]
    
    result: dict[str, str] = {}
    
    # Process each range as a separate query (don gian + de debug)
    # Co the batch nhieu ranges thanh 1 query nhung phuc tap hon WHERE clause
    for account_from, account_to in ranges:
        if not account_from:
            continue
        if not account_to or account_to == account_from:
            # Single account - dung get_skat_data
            single_conditions = base_conditions + [builder.eq('SAKNR', [account_from])]
            where = builder.merge(single_conditions)
            rows = sap.read_table('SKAT', SKAT_FIELDS, where=where)
        else:
            # Range - dung >= AND <=
            range_conditions = [
                builder.compare('SAKNR', '>=', account_from),
                builder.compare('SAKNR', '<=', account_to),
            ]
            all_conditions = base_conditions + range_conditions
            where = builder.merge(all_conditions)
            rows = sap.read_table('SKAT', SKAT_FIELDS, where=where)
        
        for row in rows:
            saknr = row.get('SAKNR', '').strip()
            txt50 = row.get('TXT50', '').strip()
            if saknr:
                # Dung TXT50, neu trong thi de empty (account ton tai nhung khong co text)
                result[saknr] = txt50
    
    log.info(f"SKAT ranges loaded {len(result)} accounts from {len(ranges)} ranges")
    return result


# =============================================================================
# 8. PRINT DOCUMENT QUERIES (cho ZRFV0004 - Print Document Report)
# =============================================================================
#
# Cac queries:
#   - get_bkpf_data()    - BKPF (Document Headers) voi range filters
#   - get_bseg_data()    - BSEG (Document Items) cho list documents
#   - get_t003t_data()   - T003T (Document Type Texts)
#   - get_kna1_data()    - KNA1 (Customer Master) → ADRNR
#   - get_lfa1_data()    - LFA1 (Vendor Master) → ADRNR
#   - get_anla_data()    - ANLA (Asset Master) → TXT50
#
# =============================================================================


def get_bkpf_data(
    sap: SAPClient,
    bukrs: str,
    fiscal_year: int = None,
    gjahr: int = None,
    belnr_from: str = '',
    belnr_to: str = '',
    blart_from: str = '',
    blart_to: str = '',
    budat_from: str = '',
    budat_to: str = '',
    cpudt_from: str = '',
    cpudt_to: str = '',
    usnam_from: str = '',
    usnam_to: str = '',
) -> list[dict]:
    """
    Lay BKPF document headers cho 1 company + nam tai chinh + filters.
    
    Tuong duong ABAP ZRFV0004:
        SELECT * FROM BKPF
        WHERE BUKRS = PM_BUKRS
        AND   GJAHR = PM_GJAHR
        AND   BELNR IN SO_BELNR
        AND   BSTAT = SPACE
        + Python-side filter: BLART, BUDAT, CPUDT, USNAM (SELECT-OPTIONS)
    
    SAP SELECT-OPTIONS semantics cho moi filter (SUA BUG):
        - Ca 2 rong       → khong filter
        - Chi 1 gia tri   → exact match (single value) - GIONG SAP
        - 2 gia tri khac  → range [low..high]
    
    Args:
        sap: SAPClient instance
        bukrs: Company Code
        gjahr: Fiscal Year (alias: fiscal_year)
        belnr_from/to: Document Number range
        blart_from/to: Document Type range
        budat_from/to: Posting Date range (YYYYMMDD)
        cpudt_from/to: Entry Date range (YYYYMMDD)
        usnam_from/to: User Name range
    
    Returns:
        List[dict] voi BKPF_FIELDS, KURSF da parse Decimal.
    """
    # Support ca 2 ten parameter
    year = gjahr if gjahr is not None else fiscal_year
    if year is None:
        raise ValueError("Phai truyen 'gjahr' hoac 'fiscal_year'")
    
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [str(year)]),
        builder.eq('BSTAT', ['']),  # BSTAT = SPACE → posted documents only
    ]
    
    # BELNR range - logic giong SAP SELECT-OPTIONS:
    # - Ca 2 deu rong → khong filter (lay het) ⚠️ NGUY HIEM neu user khong y thuc!
    # - Ca 2 cung gia tri → eq filter (single document)
    # - Chi 1 trong 2 co gia tri → eq filter voi gia tri do (single document)
    # - Ca 2 khac nhau → range filter
    if belnr_from and belnr_to:
        if belnr_from == belnr_to:
            conditions.append(builder.eq('BELNR', [belnr_from]))
        else:
            conditions.append(builder.compare('BELNR', '>=', belnr_from))
            conditions.append(builder.compare('BELNR', '<=', belnr_to))
    elif belnr_from:
        # Chi co belnr_from → user co the y la 1 document cu the
        # Theo logic SAP, neu user nhap 1 gia tri vao SELECT-OPTIONS thi se filter EXACT match
        conditions.append(builder.eq('BELNR', [belnr_from]))
    elif belnr_to:
        # Chi co belnr_to → tuong tu, treat as single
        conditions.append(builder.eq('BELNR', [belnr_to]))
    # Ca 2 deu rong → khong filter
    
    where = builder.merge(conditions)
    
    # Lay BKPF voi full BKPF_FIELDS
    # Note: KURSF DEC(9,5) co the bi truncate khi rate > 100 (vd JPY = 159.12)
    # → '*9.12000-' thay vi '159.12000-' do gioi han field width cua RFC_READ_TABLE.
    # → zfv0004.py se tinh lai KURSF chinh xac tu WRBTR/DMBTR cua items.
    rows = sap.read_table('BKPF', BKPF_FIELDS, where=where)
    
    # Python-side filter dung helper SELECT-OPTIONS semantics
    # FIX: Truoc day dung `<`/`>` lam case `from='SA', to=''` lay TAT CA >= SA
    # (vd lay ca SB, SC, TX...). Bay gio dung exact match cho single value.
    filtered = []
    for r in rows:
        if not _select_options_filter(r.get('BLART', ''), blart_from, blart_to):
            continue
        if not _select_options_filter(r.get('BUDAT', ''), budat_from, budat_to):
            continue
        if not _select_options_filter(r.get('CPUDT', ''), cpudt_from, cpudt_to):
            continue
        if not _select_options_filter(r.get('USNAM', ''), usnam_from, usnam_to):
            continue
        filtered.append(r)
    
    # Parse KURSF (exchange rate)
    # Note: KURSF DEC(9,5) co the bi overflow ('*9.12000-' thay vi '159.12000-')
    # khi rate > 100 (vd JPY/USD). Day la limitation cua RFC_READ_TABLE field width.
    # → zfv0004.py kiem tra '_KURSF_RAW' de detect overflow va compute tu items.
    for r in filtered:
        raw_kursf = r.get('KURSF', '')
        r['_KURSF_RAW'] = raw_kursf  # giu raw string de detect '*' overflow sau
        r['KURSF'] = _parse_decimal(raw_kursf)
    
    log.info(f"BKPF loaded {len(filtered)}/{len(rows)} documents after filter")
    return filtered


def get_bseg_data(
    sap: SAPClient,
    bukrs: str,
    fiscal_year: int = None,
    gjahr: int = None,
    belnr_list: list[str] = None,
) -> list[dict]:
    """
    Lay BSEG document items cho 1 list documents.
    
    Tuong duong ABAP:
        SELECT * FROM BSEG WHERE BUKRS = PM_BUKRS
                            AND GJAHR = PM_GJAHR
                            AND BELNR IN SO_BELNR.
    
    Args:
        sap: SAPClient instance
        bukrs: Company Code
        gjahr: Fiscal Year (alias: fiscal_year)
        belnr_list: Document numbers
    
    Returns:
        List[dict] voi BSEG_FIELDS, WRBTR/DMBTR da parse Decimal.
    """
    year = gjahr if gjahr is not None else fiscal_year
    if year is None:
        raise ValueError("Phai truyen 'gjahr' hoac 'fiscal_year'")
    
    if not belnr_list:
        return []
    
    builder = WhereConditionBuilder()
    
    base_conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [str(year)]),
    ]
    
    # Batch BELNR
    BATCH_BELNR = 30
    
    if len(belnr_list) <= BATCH_BELNR:
        conditions = base_conditions + [builder.eq('BELNR', belnr_list)]
        where = builder.merge(conditions)
        raw_rows = sap.read_table('BSEG', BSEG_FIELDS, where=where)
    else:
        raw_rows = []
        for i in range(0, len(belnr_list), BATCH_BELNR):
            batch = belnr_list[i:i + BATCH_BELNR]
            conditions = base_conditions + [builder.eq('BELNR', batch)]
            where = builder.merge(conditions)
            chunk = sap.read_table('BSEG', BSEG_FIELDS, where=where)
            raw_rows.extend(chunk)
        log.info(
            f"BSEG batched: {len(belnr_list)} documents in "
            f"{(len(belnr_list) + BATCH_BELNR - 1) // BATCH_BELNR} batches, "
            f"got {len(raw_rows)} items"
        )
    
    # Parse amounts
    for row in raw_rows:
        row['WRBTR'] = _parse_decimal(row.get('WRBTR', ''))
        row['DMBTR'] = _parse_decimal(row.get('DMBTR', ''))
    
    return raw_rows


def get_t003t_data(sap: SAPClient, spras: str = 'E') -> list[dict]:
    """
    Lay text mo ta cua Document Types.
    
    Tuong duong ABAP:
        SELECT BLART LTEXT FROM T003T WHERE SPRAS = SY-LANGU.
    """
    builder = WhereConditionBuilder()
    where = builder.eq('SPRAS', [spras])
    return sap.read_table('T003T', T003T_FIELDS, where=where)


def get_kna1_data(sap: SAPClient, kunnr_list: list[str]) -> list[dict]:
    """
    Lay ADRNR cho list customers tu KNA1.
    
    Tuong duong ABAP:
        SELECT SINGLE ADRNR FROM KNA1 WHERE KUNNR = BSEG-KUNNR.
    """
    if not kunnr_list:
        return []
    
    kunnr_list = list(set(kunnr_list))  # dedupe
    builder = WhereConditionBuilder()
    
    BATCH = 30
    if len(kunnr_list) <= BATCH:
        where = builder.eq('KUNNR', kunnr_list)
        return sap.read_table('KNA1', KNA1_FIELDS, where=where)
    
    all_rows = []
    for i in range(0, len(kunnr_list), BATCH):
        batch = kunnr_list[i:i + BATCH]
        where = builder.eq('KUNNR', batch)
        all_rows.extend(sap.read_table('KNA1', KNA1_FIELDS, where=where))
    return all_rows


def get_lfa1_data(sap: SAPClient, lifnr_list: list[str]) -> list[dict]:
    """
    Lay ADRNR cho list vendors tu LFA1.
    
    Tuong duong ABAP:
        SELECT SINGLE ADRNR FROM LFA1 WHERE LIFNR = BSEG-LIFNR.
    """
    if not lifnr_list:
        return []
    
    lifnr_list = list(set(lifnr_list))
    builder = WhereConditionBuilder()
    
    BATCH = 30
    if len(lifnr_list) <= BATCH:
        where = builder.eq('LIFNR', lifnr_list)
        return sap.read_table('LFA1', LFA1_FIELDS, where=where)
    
    all_rows = []
    for i in range(0, len(lifnr_list), BATCH):
        batch = lifnr_list[i:i + BATCH]
        where = builder.eq('LIFNR', batch)
        all_rows.extend(sap.read_table('LFA1', LFA1_FIELDS, where=where))
    return all_rows


def get_anla_data(
    sap: SAPClient,
    bukrs: str,
    asset_keys: list[tuple[str, str]],
) -> dict[tuple[str, str], str]:
    """
    Lay TXT50 cho list (ANLN1, ANLN2) tuples tu ANLA.
    
    Tuong duong ABAP:
        SELECT SINGLE TXT50 FROM ANLA INTO i_item-name1
            WHERE BUKRS = BSEG-BUKRS
              AND ANLN1 = BSEG-ANLN1
              AND ANLN2 = BSEG-ANLN2.
    
    Args:
        sap: SAPClient instance
        bukrs: Company Code
        asset_keys: List of (ANLN1, ANLN2) tuples
    
    Returns:
        dict {(anln1, anln2): txt50}
    """
    if not asset_keys:
        return {}
    
    # Lay unique ANLN1 (RFC_READ_TABLE khong support tuple condition tot)
    anln1_list = list(set(k[0] for k in asset_keys))
    
    builder = WhereConditionBuilder()
    
    BATCH = 30
    all_rows = []
    
    for i in range(0, len(anln1_list), BATCH):
        batch = anln1_list[i:i + BATCH]
        conditions = [
            builder.eq('BUKRS', [bukrs]),
            builder.eq('ANLN1', batch),
        ]
        where = builder.merge(conditions)
        chunk = sap.read_table('ANLA', ANLA_FIELDS, where=where)
        all_rows.extend(chunk)
    
    # Filter Python-side cho tung tuple chinh xac
    asset_keys_set = set(asset_keys)
    result = {}
    for r in all_rows:
        key = (r.get('ANLN1', '').strip(), r.get('ANLN2', '').strip())
        if key in asset_keys_set:
            txt = r.get('TXT50', '').strip()
            if txt:
                result[key] = txt
    
    return result
