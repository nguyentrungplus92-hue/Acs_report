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
  9. BANKROLL QUERIES    - get_bsis_data, get_skb1_data (cho ZRFV0005)
 10. FIXED ASSET QUERIES - get_anla_full_data, get_anlb/anlc/anlp/anlv/anlbzw_data,
                            get_t087t_data, get_t093b_currency, get_lfa1_adrnr,
                            get_adrc_name1 (cho ZRFV0007)
 11. EXPENSE DETAIL QUERIES - get_onrks_data, get_cosp_data, get_coss_data,
                            get_cskt_data, get_ska1_bilkt (cho ZRFV0010)
 12. EXPENSE DETAIL PCA   - get_glpct_pca_data, get_cepct_data (cho ZRFV0011)
 13. PC INCREASE/DECREASE - get_tka02_kokrs, load_profit_center_hierarchy,
                            get_glpct_full_data, get_cepc_for_groups,
                            get_set_all_descriptions (cho ZRFV0012)
 14. ASSET PROOF LIST    - get_anlav_data, get_anlv_data_zfv015,
                            get_anlb_data_zfv015, get_anek_data, get_anepv_data,
                            get_t093b_data_zfv015, get_tabwt_data,
                            get_lfa1_with_names, get_bkpf_reverse_docs
                            (cho ZRFV0015 - Asset Proof List, Bang ke tai san)
                            Note: Cac functions co suffix '_zfv015' la rename
                            tu Section 10 (ZRFV0007) de tranh xung dot - 
                            semantic khac (filter logic don gian hon).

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
    # Transaction Currency fields (cho ZFV0005 - balance fwd in TC)
    'TSLVT',
    'TSL01', 'TSL02', 'TSL03', 'TSL04', 'TSL05', 'TSL06',
    'TSL07', 'TSL08', 'TSL09', 'TSL10', 'TSL11', 'TSL12',
    'TSL13', 'TSL14', 'TSL15', 'TSL16',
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

# BSIS - Accounting: Secondary Index for G/L Accounts (cho ZRFV0005)
# Dung de query open items theo BUKRS + HKONT + BUDAT range
BSIS_FIELDS = [
    'BUKRS', 'HKONT', 'GJAHR', 'BELNR', 'BUZEI',
    'BUDAT', 'WAERS', 'SHKZG', 'XNEGP',
    'WRBTR', 'DMBTR',
]

# SKB1 - G/L Account Master (Company Code) - cho ZRFV0005 lay account currency
SKB1_FIELDS = ['BUKRS', 'SAKNR', 'WAERS']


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


# =============================================================================
# 9. BANKROLL STATUS QUERIES (cho ZRFV0005 - Bankroll Status Daily Report)
# =============================================================================
#
# Cac queries:
#   - get_bsis_data()    - BSIS (Open Items by G/L Account) voi BUDAT range
#   - get_skb1_data()    - SKB1 (G/L Account in Company Code - lay account currency)
#
# =============================================================================


def get_bsis_data(
    sap: SAPClient,
    bukrs_list: list[str],
    hkont_patterns: list[tuple[str, str]] | None = None,
    hkont_list: list[str] | None = None,
    budat_from: str = '',
    budat_to: str = '',
) -> list[dict]:
    """
    Lay BSIS open items cho list company codes + filter HKONT + BUDAT range.
    
    Tuong duong ABAP ZRFV0005:
        SELECT * FROM BSIS
        WHERE BUKRS IN SO_BUKRS
        AND   HKONT IN PA-HKONT  (CP patterns hoac eq accounts)
        AND   BUDAT >= P_MONBG
        AND   BUDAT <= PM_KEYDT.
    
    Args:
        sap: SAPClient instance
        bukrs_list: List of Company Codes
        hkont_patterns: List of (prefix, mode) tuples for LIKE patterns
                        vd: [('1111', 'CP'), ('1112', 'CP'), ('1113', 'CP')]
                        → WHERE HKONT LIKE '1111%' OR HKONT LIKE '1112%' OR HKONT LIKE '1113%'
        hkont_list: List of exact accounts (alternative to patterns)
        budat_from: Posting Date from (YYYYMMDD)
        budat_to: Posting Date to (YYYYMMDD)
    
    Returns:
        List[dict] voi BSIS_FIELDS, WRBTR/DMBTR da parse Decimal.
    """
    if not bukrs_list:
        return []
    
    builder = WhereConditionBuilder()
    
    base_conditions = [
        builder.eq('BUKRS', bukrs_list),
    ]
    
    # BUDAT range filter
    if budat_from:
        base_conditions.append(builder.compare('BUDAT', '>=', budat_from))
    if budat_to:
        base_conditions.append(builder.compare('BUDAT', '<=', budat_to))
    
    all_rows = []
    
    if hkont_patterns:
        # Query rieng cho moi pattern (vd '1111%') de tranh WHERE clause qua dai
        for pattern, mode in hkont_patterns:
            # Mode 'CP' (contains pattern) → use LIKE
            if mode == 'CP':
                pattern_sql = pattern + '%' if not pattern.endswith('%') else pattern
                pattern_cond = builder.compare('HKONT', 'LIKE', pattern_sql)
                conditions = base_conditions + [pattern_cond]
                where = builder.merge(conditions)
                rows = sap.read_table('BSIS', BSIS_FIELDS, where=where)
                all_rows.extend(rows)
            else:  # 'EQ' - exact match
                cond = builder.eq('HKONT', [pattern])
                conditions = base_conditions + [cond]
                where = builder.merge(conditions)
                rows = sap.read_table('BSIS', BSIS_FIELDS, where=where)
                all_rows.extend(rows)
    elif hkont_list:
        # Batch eq match
        BATCH_HKONT = 30
        for i in range(0, len(hkont_list), BATCH_HKONT):
            batch = hkont_list[i:i + BATCH_HKONT]
            conditions = base_conditions + [builder.eq('HKONT', batch)]
            where = builder.merge(conditions)
            rows = sap.read_table('BSIS', BSIS_FIELDS, where=where)
            all_rows.extend(rows)
    else:
        # No HKONT filter
        where = builder.merge(base_conditions)
        all_rows = sap.read_table('BSIS', BSIS_FIELDS, where=where)
    
    # Dedupe (vi cac patterns co the chong nhau)
    seen = set()
    deduped = []
    for r in all_rows:
        key = (r.get('BUKRS', ''), r.get('BELNR', ''),
               r.get('GJAHR', ''), r.get('BUZEI', ''))
        if key not in seen:
            seen.add(key)
            deduped.append(r)
    
    # Parse amounts
    for row in deduped:
        row['WRBTR'] = _parse_decimal(row.get('WRBTR', ''))
        row['DMBTR'] = _parse_decimal(row.get('DMBTR', ''))
    
    log.info(
        f"BSIS loaded {len(deduped)} rows "
        f"(from {len(all_rows)} raw, {len(hkont_patterns or [])} patterns)"
    )
    return deduped


def get_skb1_data(
    sap: SAPClient,
    bukrs: str,
    accounts: list[str],
) -> dict[str, str]:
    """
    Lay account currency (WAERS) cho list accounts trong 1 Company Code.
    
    Tuong duong ABAP:
        SELECT SINGLE WAERS FROM SKB1
        WHERE BUKRS = bsis-bukrs AND SAKNR = bsis-hkont.
    
    Args:
        sap: SAPClient instance
        bukrs: Company Code
        accounts: List G/L Account numbers
    
    Returns:
        dict {saknr: waers}
    """
    if not accounts:
        return {}
    
    accounts = list(set(accounts))  # dedupe
    builder = WhereConditionBuilder()
    
    BATCH = 30
    all_rows = []
    for i in range(0, len(accounts), BATCH):
        batch = accounts[i:i + BATCH]
        conditions = [
            builder.eq('BUKRS', [bukrs]),
            builder.eq('SAKNR', batch),
        ]
        where = builder.merge(conditions)
        rows = sap.read_table('SKB1', SKB1_FIELDS, where=where)
        all_rows.extend(rows)
    
    result = {}
    for r in all_rows:
        saknr = r.get('SAKNR', '').strip()
        waers = r.get('WAERS', '').strip()
        if saknr:
            result[saknr] = waers
    
    return result


# =============================================================================
# 10. FIXED ASSET QUERIES (cho ZRFV0007 - Fixed Asset Depreciation List)
# =============================================================================
#
# Cac queries:
#   - get_anla_full_data()   - ANLA full fields (19 cols cho asset detail)
#   - get_anlb_data()        - ANLB (Depreciation terms)
#   - get_anlc_data()        - ANLC (Asset values - acquisition + book value)
#   - get_anlp_data()        - ANLP (Periodic depreciation values - monthly)
#   - get_anlv_data()        - ANLV (Time-dependent allocation - insurance type)
#   - get_anlbzw_data()      - ANLBZW (Asset-specific base values - PCV base %)
#   - get_t087t_data()       - T087T (Evaluation group text)
#   - get_t093b_currency()   - T093B (Currency per depreciation area)
#   - get_lfa1_adrnr()       - LFA1 (Vendor → ADRNR) - returns dict
#   - get_adrc_name1()       - ADRC (Address → NAME1) - returns dict
#
# Note: 
#   Section 8 da co ANLA_FIELDS (4 fields - chi TXT50) va LFA1_FIELDS.
#   Section 10 dung tên rieng ANLA_FULL_FIELDS de tranh conflict.
# =============================================================================


# ANLA - Asset master (full fields cho ZFV0007)
# 
# NOTE: SAP S/4HANA va ECC khac nhau ve ANLA fields:
#   - Field LIEFE (vendor free text): co the khong ton tai trong S/4HANA
#   - Field ADATU: thuong nam o ANLZ (time-dependent) chu khong phai ANLA
#   - Field XSTIL, XAFABCH: optional - tuy enhancement pack
#   - Field STORT, RAUMN, KOSTL: trong S/4HANA co the moved sang ANLZ
#
# → Chi giu MINIMUM SAFE FIELDS de tranh FIELD_NOT_VALID error.
#   Cac fields khac (STORT, RAUMN, KOSTL, ORD41, ORD43, ADATU) load tu ANLZ neu can.
ANLA_FULL_FIELDS = [
    'BUKRS',    # Company Code
    'ANLN1',    # Main Asset Number
    'ANLN2',    # Asset Sub-number
    'ANLKL',    # Asset Class
    'TXT50',    # Asset description
    'TXA50',    # Description 2
    'AKTIV',    # Asset capitalization date
    'LIFNR',    # Vendor
    'MENGE',    # Quantity
    'MEINS',    # Unit
]

# ANLA - Optional fields (probe one by one neu can - co the khong ton tai)
# 
# Based on user system probe results (V010 - Panasonic Vietnam):
#   Available: LIEFE, ORD41, ORD43, XAFABCH
#   NOT available in ANLA: STORT, RAUMN, KOSTL, XSTIL, ADATU
#   (Cac field nay co the o ANLZ - time-dependent allocation table)
# 
# Giu list nay de support cac system khac, code se auto probe + skip neu missing.
ANLA_OPTIONAL_FIELDS = [
    'LIEFE',    # Supplier name (free text) - co the khong co
    'STORT',    # Location (V010: not in ANLA)
    'RAUMN',    # Room (V010: not in ANLA)
    'KOSTL',    # Cost Center (V010: not in ANLA, co the o ANLZ)
    'ORD41',    # Evaluation group 1
    'ORD43',    # Evaluation group 3
    'XSTIL',    # Asset shutdown (V010: not in ANLA)
    'XAFABCH',  # Asset acquired used
    'ADATU',    # Date for beginning of validity (V010: not in ANLA, thuong o ANLZ)
    # Fields de filter assets deactivated/deleted (giong SAP ABAP CHECK):
    'DEAKT',    # Deactivation date (asset retired)
    'XLOEV',    # Deletion flag (asset marked for deletion)
]

# ANLZ - Time-dependent asset allocation (KOSTL, STORT, RAUMN, ORD41, ORD43...)
# Trong V010 system, cac fields location/cost center nam o day chu khong phai ANLA
ANLZ_FIELDS = [
    'BUKRS',
    'ANLN1',
    'ANLN2',
    'BDATU',    # Valid to date (filter latest)
    'KOSTL',    # Cost Center
    'STORT',    # Location
    'RAUMN',    # Room
]

# ANLZ - Optional fields (probe pattern)
ANLZ_OPTIONAL_FIELDS = [
    'ORD41',
    'ORD43',
    'GSBER',    # Business area
]

# ANLB - Depreciation terms
ANLB_FIELDS = [
    'BUKRS',
    'ANLN1',
    'ANLN2',
    'AFABE',    # Depreciation area
    'NDJAR',    # Useful life in years
    'NDPER',    # Useful life in periods
    'AFASL',    # Depreciation key
    'BDATU',    # Valid to date (de filter latest record)
]

# ANLC - Asset values (current year)
ANLC_FIELDS = [
    'BUKRS',
    'ANLN1',
    'ANLN2',
    'AFABE',
    'GJAHR',    # Fiscal year
    'KANSW',    # Cumulative acquisition value (book)
    'ANSWL',    # Asset acquisition value
    'KNAFA',    # Cumulative ordinary depreciation
    'NAFAG',    # Ordinary depreciation posted this year
]

# ANLP - Periodic values (monthly)
ANLP_FIELDS = [
    'BUKRS',
    'ANLN1',
    'ANLN2',
    'AFBNR',    # Depreciation calculation number ('01')
    'GJAHR',    # Fiscal year
    'PERAF',    # Period
    'AFABER',   # Depreciation area
    'NAFAZ',    # Periodic depreciation amount
]

# ANLV - Time-dependent asset allocation
ANLV_FIELDS = [
    'BUKRS',
    'ANLN1',
    'ANLN2',
    'VSART',    # Asset insurance type
    'BDATU',    # Valid to (filter latest)
]

# ANLBZW - Asset-specific base values
ANLBZW_FIELDS = [
    'BUKRS',
    'ANLN1',
    'ANLN2',
    'AFABE',     # Depreciation area
    'BGJAHR',    # Valid to fiscal year ('9999')
    'BDATU',     # Valid to date (for picking latest)
    'BZWERTART', # Base value type (01, 02, ...)
    'BZWPRZ',    # Base value percentage
    'BZWBETR',   # Base value amount (actual dep base $ - dung truc tiep)
]

# T087T - Evaluation group text
T087T_FIELDS = [
    'SPRAS',    # Language
    'ORDNR',    # Evaluation group number
    'ORD4X',    # Evaluation group key
    'ORDTX',    # Short text
]

# T093B - Depreciation area currency
T093B_FIELDS = [
    'BUKRS',
    'AFABE',    # Depreciation area
    'WAERS',    # Currency
]


def _select_options_to_where(builder, field: str, options: list[tuple]) -> list[dict]:
    """
    Helper: convert SELECT-OPTIONS list (sign, opt, low, high) thanh WHERE.
    
    Args:
        builder: WhereConditionBuilder
        field: field name
        options: list of (sign, opt, low, high) tuples
                 sign='I' (include), opt='EQ','BT','GE','LE'
    
    Returns: list of WHERE conditions
    """
    if not options:
        return []
    
    # Simple version: chi support 1 option, single value/range
    sign, opt, low, high = options[0]
    
    if opt == 'BT':
        return [
            {'TEXT': f"( {field} >= '{low}'"},
            {'TEXT': f" AND {field} <= '{high}' )"},
        ]
    elif opt == 'GE':
        return builder.compare(field, '>=', low)
    elif opt == 'LE':
        return builder.compare(field, '<=', high or low)
    else:  # EQ
        return builder.eq(field, [low])


def get_anla_full_data(
    sap: SAPClient,
    bukrs_list: list[str],
    anln1_options: list[tuple] | None = None,
    anln2_options: list[tuple] | None = None,
    aktiv_from: str | None = None,
    aktiv_to: str | None = None,
    anlkl_options: list[tuple] | None = None,
    lifnr_options: list[tuple] | None = None,
    kostl_options: list[tuple] | None = None,
    stort_options: list[tuple] | None = None,
    adatu_from: str | None = None,
    adatu_to: str | None = None,
) -> list[dict]:
    """
    Query ANLA fields (cho ZFV0007).
    
    Khac voi get_anla_data() trong Section 8 (chi lay TXT50 cho ZRFV0004),
    ham nay lay nhieu fields hon cho asset detail report.
    
    Strategy: 
      1. Load CORE fields (chac chan co) bang ANLA_FULL_FIELDS
      2. Probe tung OPTIONAL field - skip neu SAP tra ve FIELD_NOT_VALID
    
    Returns list of dict, each row la 1 asset.
    """
    builder = WhereConditionBuilder()
    conditions = [builder.eq('BUKRS', bukrs_list)]
    
    if anln1_options:
        conditions.append(_select_options_to_where(builder, 'ANLN1', anln1_options))
    if anln2_options:
        conditions.append(_select_options_to_where(builder, 'ANLN2', anln2_options))
    if anlkl_options:
        conditions.append(_select_options_to_where(builder, 'ANLKL', anlkl_options))
    if lifnr_options:
        conditions.append(_select_options_to_where(builder, 'LIFNR', lifnr_options))
    
    # NOTE: kostl_options, stort_options khong dung trong WHERE 
    # vi KOSTL/STORT co the la optional fields - filter Python-side sau
    
    if aktiv_from:
        conditions.append(builder.compare('AKTIV', '>=', aktiv_from))
    if aktiv_to:
        conditions.append(builder.compare('AKTIV', '<=', aktiv_to))
    
    # NOTE: adatu range cung filter Python-side vi ADATU optional
    
    # Filter cleanup empty conditions
    conditions = [c for c in conditions if c]
    where = builder.merge(conditions)
    
    # Step 1: Load CORE fields (safe)
    rows = sap.read_table('ANLA', ANLA_FULL_FIELDS, where=where)
    log.info(f"ANLA core fields loaded: {len(rows)} assets")
    
    if not rows:
        return rows
    
    # Step 2: Probe optional fields - thu 1 lan voi tat ca, neu fail thi thu tung field
    # Index rows theo (ANLN1, ANLN2) de merge sau
    row_index = {}
    for r in rows:
        key = (r.get('ANLN1', '').strip(), r.get('ANLN2', '').strip())
        row_index[key] = r
        # Set default value cho cac optional fields (empty)
        for opt_field in ANLA_OPTIONAL_FIELDS:
            r.setdefault(opt_field, '')
    
    # Thu load tat ca optional fields cung luc - performance tot nhat
    try:
        opt_fields_with_key = ['ANLN1', 'ANLN2'] + ANLA_OPTIONAL_FIELDS
        opt_rows = sap.read_table('ANLA', opt_fields_with_key, where=where)
        # Merge vao rows chinh
        for opt_r in opt_rows:
            key = (opt_r.get('ANLN1', '').strip(), opt_r.get('ANLN2', '').strip())
            if key in row_index:
                target = row_index[key]
                for fld in ANLA_OPTIONAL_FIELDS:
                    if opt_r.get(fld, ''):
                        target[fld] = opt_r[fld]
        log.info(f"ANLA optional fields loaded together: {ANLA_OPTIONAL_FIELDS}")
    except Exception as e:
        log.warning(f"ANLA optional fields batch failed: {str(e)[:100]} - probing one-by-one")
        # Thu tung field rieng le
        for opt_field in ANLA_OPTIONAL_FIELDS:
            try:
                opt_rows = sap.read_table('ANLA', ['ANLN1', 'ANLN2', opt_field], where=where)
                for opt_r in opt_rows:
                    key = (opt_r.get('ANLN1', '').strip(), opt_r.get('ANLN2', '').strip())
                    if key in row_index and opt_r.get(opt_field, ''):
                        row_index[key][opt_field] = opt_r[opt_field]
                log.info(f"  ANLA optional field OK: {opt_field}")
            except Exception as e2:
                log.warning(f"  ANLA field NOT AVAILABLE in this system: {opt_field}")
    
    # Step 3: Python-side filter cho fields KHONG dung trong WHERE
    def _matches_options(value: str, options: list[tuple] | None) -> bool:
        """Check if value matches SELECT-OPTIONS list."""
        if not options:
            return True
        for sign, opt, low, high in options:
            if opt == 'BT':
                if low <= value <= high:
                    return True
            elif opt == 'GE':
                if value >= low:
                    return True
            elif opt == 'LE':
                if value <= (high or low):
                    return True
            else:  # EQ
                if value == low:
                    return True
        return False
    
    filtered_rows = []
    for r in rows:
        # kostl filter
        if kostl_options and not _matches_options(r.get('KOSTL', '').strip(), kostl_options):
            continue
        # stort filter
        if stort_options and not _matches_options(r.get('STORT', '').strip(), stort_options):
            continue
        # adatu range filter
        adatu = r.get('ADATU', '').strip()
        if adatu_from and adatu and adatu < adatu_from:
            continue
        if adatu_to and adatu and adatu > adatu_to:
            continue
        filtered_rows.append(r)
    
    log.info(f"ANLA after Python filters: {len(filtered_rows)} assets")
    return filtered_rows


def get_anlz_data(
    sap: SAPClient,
    bukrs: str,
) -> dict[tuple, dict]:
    """
    Query ANLZ - time-dependent asset allocation.
    
    Trong nhieu SAP system (especially S/4HANA), cac fields nhu KOSTL, STORT, RAUMN
    nam o ANLZ chu khong phai ANLA. ANLZ co thoi gian hieu luc (BDATU).
    
    Returns dict keyed by (ANLN1, ANLN2) → record (with latest BDATU).
    
    Note: Probe optional fields (ORD41, ORD43, GSBER) - skip neu missing.
    Return empty dict neu ANLZ table khong ton tai.
    """
    try:
        builder = WhereConditionBuilder()
        where = builder.eq('BUKRS', [bukrs])
        rows = sap.read_table('ANLZ', ANLZ_FIELDS, where=where)
        log.info(f"ANLZ core fields loaded: {len(rows)} records")
    except Exception as e:
        log.warning(
            f"ANLZ table not available: {str(e)[:120]}. "
            f"Cost Center / Location se bo trong."
        )
        return {}
    
    if not rows:
        return {}
    
    # Index by (ANLN1, ANLN2) - keep latest BDATU
    by_key = {}
    for r in rows:
        anln1 = r.get('ANLN1', '').strip()
        anln2 = r.get('ANLN2', '').strip()
        bdatu = r.get('BDATU', '')
        if not anln1:
            continue
        # Default optional fields
        for opt_field in ANLZ_OPTIONAL_FIELDS:
            r.setdefault(opt_field, '')
        key = (anln1, anln2)
        existing = by_key.get(key)
        if existing is None or bdatu > existing.get('BDATU', ''):
            by_key[key] = r
    
    # Try to load optional fields cung luc
    try:
        opt_fields_with_key = ['ANLN1', 'ANLN2', 'BDATU'] + ANLZ_OPTIONAL_FIELDS
        builder = WhereConditionBuilder()
        where = builder.eq('BUKRS', [bukrs])
        opt_rows = sap.read_table('ANLZ', opt_fields_with_key, where=where)
        # Merge into by_key - chi merge cho record latest BDATU
        opt_index = {}
        for r in opt_rows:
            anln1 = r.get('ANLN1', '').strip()
            anln2 = r.get('ANLN2', '').strip()
            bdatu = r.get('BDATU', '')
            if not anln1:
                continue
            key = (anln1, anln2)
            existing = opt_index.get(key)
            if existing is None or bdatu > existing.get('BDATU', ''):
                opt_index[key] = r
        # Merge
        for key, target in by_key.items():
            opt_r = opt_index.get(key)
            if opt_r:
                for fld in ANLZ_OPTIONAL_FIELDS:
                    if opt_r.get(fld, ''):
                        target[fld] = opt_r[fld]
        log.info(f"ANLZ optional fields loaded: {ANLZ_OPTIONAL_FIELDS}")
    except Exception as e:
        log.warning(f"ANLZ optional fields not available: {str(e)[:80]}")
    
    log.info(f"ANLZ final loaded: {len(by_key)} records")
    return by_key


def get_anlb_data(
    sap: SAPClient,
    bukrs: str,
    afabe_list: list[str],
) -> dict[tuple, dict]:
    """
    Query ANLB - depreciation terms cho 2+ areas.
    
    Returns dict keyed by (ANLN1, ANLN2, AFABE).
    Lay record co BDATU lon nhat (= record hieu luc moi nhat).
    """
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('AFABE', afabe_list),
    ]
    where = builder.merge(conditions)
    rows = sap.read_table('ANLB', ANLB_FIELDS, where=where)
    
    # Filter latest record per (ANLN1, ANLN2, AFABE) - lay BDATU max
    by_key = {}
    for r in rows:
        anln1 = r.get('ANLN1', '').strip()
        anln2 = r.get('ANLN2', '').strip()
        afabe = r.get('AFABE', '').strip()
        bdatu = r.get('BDATU', '')
        if not anln1:
            continue
        key = (anln1, anln2, afabe)
        existing = by_key.get(key)
        if existing is None or bdatu > existing.get('BDATU', ''):
            by_key[key] = r
    
    log.info(f"ANLB loaded: {len(by_key)} records (areas={afabe_list})")
    return by_key


def get_anlc_data(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    afabe_list: list[str],
) -> dict[tuple, dict]:
    """
    Query ANLC - asset values for given fiscal year.
    
    Returns dict keyed by (ANLN1, ANLN2, AFABE).
    Amount fields da parse Decimal.
    """
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [gjahr]),
        builder.eq('AFABE', afabe_list),
    ]
    where = builder.merge(conditions)
    rows = sap.read_table('ANLC', ANLC_FIELDS, where=where)
    
    # Parse amounts to Decimal
    amount_fields = ['KANSW', 'ANSWL', 'KNAFA', 'NAFAG']
    for r in rows:
        for f in amount_fields:
            r[f] = _parse_decimal(r.get(f, ''))
    
    by_key = {}
    for r in rows:
        anln1 = r.get('ANLN1', '').strip()
        anln2 = r.get('ANLN2', '').strip()
        afabe = r.get('AFABE', '').strip()
        if not anln1:
            continue
        by_key[(anln1, anln2, afabe)] = r
    log.info(f"ANLC loaded: {len(by_key)} records (gjahr={gjahr})")
    return by_key


def get_anlp_data(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    period: str,
    afaber_list: list[str],
    afbnr: str = '01',
) -> dict[tuple, dict]:
    """
    Query ANLP - periodic depreciation values (monthly).
    
    Returns dict keyed by (ANLN1, ANLN2, AFABER, PERAF) → record.
    
    IMPORTANT: Loads ALL periods 1..current_period (not just current period).
    Caller can sum NAFAZ across periods for YTD calculation.
    
    Filter: GJAHR + PERAF in [001..current_period] + AFBNR (default '01').
    """
    try:
        period_int = int(period)
        # Build period range: 001, 002, ..., NNN
        period_list = [str(p).zfill(3) for p in range(1, period_int + 1)]
        
        builder = WhereConditionBuilder()
        conditions = [
            builder.eq('BUKRS', [bukrs]),
            builder.eq('GJAHR', [gjahr]),
            builder.eq('PERAF', period_list),
            builder.eq('AFBNR', [afbnr]),
            builder.eq('AFABER', afaber_list),
        ]
        where = builder.merge(conditions)
        rows = sap.read_table('ANLP', ANLP_FIELDS, where=where)
    except Exception as e:
        log.warning(
            f"ANLP query failed: {str(e)[:120]}. "
            f"YTD depreciation se khong tinh duoc tu ANLP."
        )
        return {}
    
    # Parse NAFAZ
    for r in rows:
        r['NAFAZ'] = _parse_decimal(r.get('NAFAZ', ''))
    
    # Key includes PERAF de phan biet cac period khac nhau
    by_key = {}
    for r in rows:
        anln1 = r.get('ANLN1', '').strip()
        anln2 = r.get('ANLN2', '').strip()
        afaber = r.get('AFABER', '').strip()
        peraf = r.get('PERAF', '').strip()
        if not anln1:
            continue
        by_key[(anln1, anln2, afaber, peraf)] = r
    log.info(f"ANLP loaded: {len(by_key)} records (periods 001..{period.zfill(3)})")
    return by_key


def get_anlv_data(
    sap: SAPClient,
    bukrs: str,
) -> dict[tuple, dict]:
    """
    Query ANLV - time-dependent allocation (cho insurance type).
    
    Returns dict keyed by (ANLN1, ANLN2) → record (latest BDATU).
    
    Note: ANLV co the khong ton tai (S/4HANA, older ECC versions).
    Return empty dict neu fail - VSART (insurance type) se bo trong.
    """
    try:
        builder = WhereConditionBuilder()
        where = builder.eq('BUKRS', [bukrs])
        rows = sap.read_table('ANLV', ANLV_FIELDS, where=where)
    except Exception as e:
        log.warning(
            f"ANLV table not available in this system: {str(e)[:120]}. "
            f"Insurance type (VSART) se bo trong."
        )
        return {}
    
    by_key = {}
    for r in rows:
        anln1 = r.get('ANLN1', '').strip()
        anln2 = r.get('ANLN2', '').strip()
        bdatu = r.get('BDATU', '')
        if not anln1:
            continue
        key = (anln1, anln2)
        existing = by_key.get(key)
        if existing is None or bdatu > existing.get('BDATU', ''):
            by_key[key] = r
    log.info(f"ANLV loaded: {len(by_key)} records")
    return by_key


def get_anlbzw_data(
    sap: SAPClient,
    bukrs: str,
    afabe: str,
    bgjahr: str = '9999',
) -> dict[tuple, dict]:
    """
    Query ANLBZW - asset-specific base values (PCV depreciation base %).
    
    Returns dict keyed by (ANLN1, ANLN2) → record (with BZWPRZ as Decimal).
    
    Notes ve V010 system:
    - V010 chi support fields: BUKRS, ANLN1, ANLN2, AFABE, BGJAHR, BZWPRZ
    - BDATU, BZWERTART, BZWBETR khong available (FIELD_NOT_VALID)
    - SELECT SINGLE per asset (chi 1 record per asset/area/year combo)
    
    KNOWN LIMITATION - BZWPRZ RFC truncation:
    BZWPRZ field type DEC(15,13). RFC_READ_TABLE truncates to 15 char width,
    causing integer part to be replaced with '*' overflow marker.
    Verified via SE16N:
      SE16N: BZWPRZ = '32.1958525345622' (16 chars, full value)
      RFC:   '*.1958525345622' (15 chars, '*' = integer overflow)
    
    Our parser strips '*' → returns '0.XXX' (decimal part only).
    The actual integer part is LOST and cannot be recovered via RFC.
    
    Workaround in zfv0007.py: reconstruct integer part as floor(pcv_months×100/36)
    which is correct for ~393 of 494 assets. The remaining ~80 assets have
    custom BZWPRZ values that cannot be recovered without ABAP function help.
    """
    # STEP 1: Query keys (full structure, no truncation issues with CHAR fields)
    key_fields = ['BUKRS', 'ANLN1', 'ANLN2', 'AFABE', 'BGJAHR']
    try:
        builder = WhereConditionBuilder()
        conditions = [
            builder.eq('BUKRS', [bukrs]),
            builder.eq('AFABE', [afabe]),
            builder.eq('BGJAHR', [bgjahr]),
        ]
        where = builder.merge(conditions)
        key_rows = sap.read_table('ANLBZW', key_fields, where=where)
    except Exception as e:
        log.warning(f"ANLBZW key query failed: {str(e)[:120]}. PCV base value se de empty.")
        return {}
    
    if not key_rows:
        log.info("ANLBZW: no records found")
        return {}
    
    # STEP 2: Query BZWPRZ alone with same WHERE.
    # 
    # KNOWN LIMITATION: RFC_READ_TABLE truncates DEC(15,13) field to 15 chars wide.
    # For values >= 10, SAP fills integer part with '*' overflow marker.
    # Verified via SE16N: real value '32.1958525345622' (16 chars)
    # RFC returns:        '*.1958525345622' (15 chars, integer LOST)
    # 
    # Strategy used: 
    #   1. Try BBP_RFC_READ_TABLE first (sometimes wider, but typically same)
    #   2. Fallback to standard RFC_READ_TABLE  
    #   3. zfv0007.py reconstructs integer part as floor(pcv_months*100/36)
    #      This correctly recovers ~393/494 assets where SAP-stored BZWPRZ
    #      matches the formula. Remaining ~80 assets have asset-specific
    #      manual overrides that cannot be recovered via RFC.
    bzwprz_rows = None
    
    if sap._conn is not None:
        # Try BBP_RFC_READ_TABLE first (extended variant)
        try:
            field_list = [{'FIELDNAME': 'BZWPRZ'}]
            result = sap._conn.call(
                'BBP_RFC_READ_TABLE',
                QUERY_TABLE='ANLBZW',
                DELIMITER=sap.delimiter,
                FIELDS=field_list,
                OPTIONS=where or [],
                ROWCOUNT=0,
            )
            data_rows = result.get('DATA', [])
            bzwprz_rows = [{'BZWPRZ': r['WA'].strip()} for r in data_rows]
        except Exception:
            bzwprz_rows = None
    
    # Fallback to standard RFC_READ_TABLE
    if bzwprz_rows is None:
        try:
            bzwprz_rows = sap.read_table('ANLBZW', ['BZWPRZ'], where=where)
        except Exception as e:
            log.warning(f"ANLBZW BZWPRZ query failed: {str(e)[:100]}")
            bzwprz_rows = []
    
    # Sanity check
    if len(bzwprz_rows) != len(key_rows):
        log.warning(
            f"ANLBZW step1/step2 mismatch: keys={len(key_rows)} vs bzwprz={len(bzwprz_rows)} - "
            "se dung query don voi co truncation"
        )
        # Fallback - try single combined query
        try:
            all_fields = key_fields + ['BZWPRZ']
            rows = sap.read_table('ANLBZW', all_fields, where=where)
        except Exception as e:
            log.warning(f"ANLBZW fallback query failed: {e}")
            return {}
    else:
        # Merge: keys + bzwprz by row index
        rows = []
        for i, key_row in enumerate(key_rows):
            merged = dict(key_row)
            if i < len(bzwprz_rows):
                merged['BZWPRZ'] = bzwprz_rows[i].get('BZWPRZ', '')
            rows.append(merged)
    
    # Parse BZWPRZ as Decimal
    for r in rows:
        r['BZWPRZ'] = _parse_decimal(r.get('BZWPRZ', ''))
    
    # Build dict (V010 has 1 record per asset per AFABE/BGJAHR, no need to aggregate)
    by_key = {}
    for r in rows:
        anln1 = r.get('ANLN1', '').strip()
        anln2 = r.get('ANLN2', '').strip()
        if not anln1:
            continue
        by_key[(anln1, anln2)] = {
            'ANLN1': anln1,
            'ANLN2': anln2,
            'BZWPRZ': r.get('BZWPRZ', Decimal('0')),
            'BZWBETR': Decimal('0'),  # Not available in V010
            'record_count': 1,
        }
    
    # ===== INTEGER PART RECOVERY VIA WHERE FILTER =====
    # SAP RFC OPTIONS support comparison ops with proper ' and ' prefix.
    # 
    # FAST APPROACH: Do 100 batch queries (one per integer 0..99).
    # Each query returns ALL assets with that exact integer part.
    # Much faster than binary search per asset.
    # 
    # Note: BZWPRZ is DEC(15,13), max value 99.9999...
    # Use BZWPRZ >= N and BZWPRZ < N+1 (avoid >= 100 due to BCD_FIELD_OVERFLOW)
    truncated_keys_set = {k for k, v in by_key.items() if 0 < v['BZWPRZ'] < 1}
    log.info(f"ANLBZW v4: {len(truncated_keys_set)} assets have truncated BZWPRZ (< 1), batch-recovering integers...")
    
    def _add_filter(base_where, filter_text):
        result = list(base_where or [])
        if result:
            result.append({'TEXT': f' and ( {filter_text} )'})
        else:
            result.append({'TEXT': f'( {filter_text} )'})
        return result
    
    if truncated_keys_set and sap._conn is not None:
        recovered_count = 0
        try:
            # Test if comparison filter works
            test_where = _add_filter(where, 'BZWPRZ < 1')
            sap.read_table('ANLBZW', ['ANLN1'], where=test_where)
            
            # OPTIMIZATION: batch query per integer 0..99
            # Each query: WHERE BZWPRZ >= N AND BZWPRZ < N+1
            # All assets returned have integer part = N
            for N in range(0, 100):
                # Avoid >= 100 (BCD_FIELD_OVERFLOW for DEC(15,13))
                if N == 99:
                    range_filter = f'BZWPRZ >= 99 and BZWPRZ < 99.9999999999999'
                elif N == 0:
                    range_filter = 'BZWPRZ < 1'
                else:
                    range_filter = f'BZWPRZ >= {N} and BZWPRZ < {N + 1}'
                
                test_where = _add_filter(where, range_filter)
                
                try:
                    range_rows = sap.read_table('ANLBZW', ['ANLN1', 'ANLN2'], where=test_where)
                    if not range_rows:
                        continue
                    
                    matched_in_truncated = 0
                    for r in range_rows:
                        k = (r.get('ANLN1', '').strip(), r.get('ANLN2', '').strip())
                        if k in truncated_keys_set and k in by_key:
                            # Reconstruct: integer N + decimal_part_from_RFC
                            decimal_part = by_key[k]['BZWPRZ']
                            by_key[k]['BZWPRZ'] = Decimal(N) + decimal_part
                            recovered_count += 1
                            matched_in_truncated += 1
                    
                    if matched_in_truncated > 0:
                        log.info(f"  integer={N}: {matched_in_truncated} assets recovered")
                except Exception as e:
                    log.warning(f"  Range integer={N} failed: {str(e)[:80]}")
                    continue
            
            log.info(f"ANLBZW: recovered integer part for {recovered_count}/{len(truncated_keys_set)} truncated assets")
        
        except Exception as e:
            err = str(e)[:150]
            log.warning(f"ANLBZW comparison filter test failed: {err}")
            log.warning("Falling back to formula-based reconstruction in zfv0007.py")
    
    log.info(f"ANLBZW loaded: {len(by_key)} unique assets (afabe={afabe})")
    return by_key


def get_t087t_data(
    sap: SAPClient,
    ordnr: str,
    spras: str = 'E',
) -> dict[str, str]:
    """
    Query T087T - evaluation group short text.
    
    Returns dict keyed by ORD4X → ORDTX.
    
    Note: T087T co the dung tên field khac trong moi system.
    Return empty dict neu fail.
    """
    try:
        builder = WhereConditionBuilder()
        conditions = [
            builder.eq('SPRAS', [spras]),
            builder.eq('ORDNR', [ordnr]),
        ]
        where = builder.merge(conditions)
        rows = sap.read_table('T087T', T087T_FIELDS, where=where)
    except Exception as e:
        log.warning(
            f"T087T table query failed: {str(e)[:120]}. "
            f"Evaluation group text se bo trong."
        )
        return {}
    
    result = {}
    for r in rows:
        ord4x = r.get('ORD4X', '').strip()
        ordtx = r.get('ORDTX', '').strip()
        if ord4x:
            result[ord4x] = ordtx
    log.info(f"T087T loaded: {len(result)} evaluation group texts (ordnr={ordnr})")
    return result


def get_t093b_currency(
    sap: SAPClient,
    bukrs: str,
    afabe_list: list[str],
) -> dict[str, str]:
    """
    Query T093B - currency per depreciation area.
    
    Returns dict keyed by AFABE → WAERS.
    """
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('AFABE', afabe_list),
    ]
    where = builder.merge(conditions)
    rows = sap.read_table('T093B', T093B_FIELDS, where=where)
    
    result = {}
    for r in rows:
        afabe = r.get('AFABE', '').strip()
        waers = r.get('WAERS', '').strip()
        if afabe:
            result[afabe] = waers
    log.info(f"T093B loaded: {len(result)} currencies (areas={afabe_list})")
    return result


def get_lfa1_adrnr(sap: SAPClient, lifnr_list: list[str]) -> dict[str, str]:
    """
    Query LFA1 - vendor master → get ADRNR (address number).
    
    Khac voi get_lfa1_data() trong Section 8 (return list), 
    ham nay return dict {lifnr: adrnr} cho ZFV0007.
    
    Returns dict keyed by LIFNR → ADRNR.
    """
    if not lifnr_list:
        return {}
    
    lifnr_list = list(set(lifnr_list))  # dedupe
    builder = WhereConditionBuilder()
    BATCH = 100
    all_rows = []
    for i in range(0, len(lifnr_list), BATCH):
        batch = lifnr_list[i:i + BATCH]
        where = builder.eq('LIFNR', batch)
        rows = sap.read_table('LFA1', LFA1_FIELDS, where=where)
        all_rows.extend(rows)
    
    result = {}
    for r in all_rows:
        lifnr = r.get('LIFNR', '').strip()
        adrnr = r.get('ADRNR', '').strip()
        if lifnr:
            result[lifnr] = adrnr
    log.info(f"LFA1 loaded: {len(result)} vendor -> ADRNR mappings")
    return result


def get_adrc_name1(sap: SAPClient, addrnumber_list: list[str]) -> dict[str, str]:
    """
    Query ADRC table - vendor/customer address names.
    
    Returns dict keyed by ADDRNUMBER → NAME1.
    Lay record dau tien tim duoc (don't filter by DATE_FROM - de don gian).
    """
    if not addrnumber_list:
        return {}
    
    addrnumber_list = list(set(addrnumber_list))  # dedupe
    builder = WhereConditionBuilder()
    BATCH = 100
    all_rows = []
    for i in range(0, len(addrnumber_list), BATCH):
        batch = addrnumber_list[i:i + BATCH]
        where = builder.eq('ADDRNUMBER', batch)
        rows = sap.read_table('ADRC', ADRC_FIELDS, where=where)
        all_rows.extend(rows)
    
    # Sort by DATE_FROM desc → lay record moi nhat (giong get_company_info)
    all_rows.sort(key=lambda r: r.get('DATE_FROM', ''), reverse=True)
    
    result = {}
    for r in all_rows:
        addrnumber = r.get('ADDRNUMBER', '').strip()
        name1 = r.get('NAME1', '').strip()
        if addrnumber and name1 and addrnumber not in result:
            result[addrnumber] = name1
    log.info(f"ADRC loaded: {len(result)} address -> NAME1 mappings")
    return result


# =============================================================================
# 11. EXPENSE DETAIL QUERIES (cho ZRFV0010 - Expense Detail List CCA)
# =============================================================================
#
# Cac queries:
#   - get_onrks_data()       - ONRKS (Object Number Index, Cost Center)
#   - get_cosp_data()        - COSP (CO Object: Cost Totals External Postings)
#   - get_coss_data()        - COSS (CO Object: Cost Totals Internal Postings)
#   - get_cskt_data()        - CSKT (Cost Center Texts)
#   - get_ska1_bilkt()       - SKA1 (Convert KSTAR -> BILKT Group Account)
#
# Tuong duong ABAP ZRFV0010 SELECT_DB_RTN -> SELECT_ONRKS/COSP/COSS/CSKT_RTN.
# Trong V010 system: KOKRS = BUKRS = V010 (Panasonic convention).
#
# =============================================================================


# ONRKS - Object Number Index, Cost Center
ONRKS_FIELDS = ['OBJNR', 'KOSTL', 'KOKRS']

# COSP - CO Object: Cost Totals for External Postings
# Periods 1-12, KEY: LEDNR OBJNR GJAHR WRTTP VERSN KSTAR HRKFT VRGNG ...
COSP_FIELDS_KEY = ['OBJNR', 'KSTAR', 'VRGNG']
COSP_FIELDS_WKG = [f'WKG{p:03d}' for p in range(1, 13)]   # WKG001..WKG012
COSP_FIELDS = COSP_FIELDS_KEY + COSP_FIELDS_WKG

# COSS - CO Object: Cost Totals for Internal Postings (same structure)
COSS_FIELDS_KEY = ['OBJNR', 'KSTAR', 'VRGNG']
COSS_FIELDS_WKG = [f'WKG{p:03d}' for p in range(1, 13)]
COSS_FIELDS = COSS_FIELDS_KEY + COSS_FIELDS_WKG

# CSKT - Cost Center Texts (KEY: SPRAS KOKRS KOSTL DATBI)
CSKT_FIELDS = ['SPRAS', 'KOKRS', 'KOSTL', 'DATBI', 'KTEXT']

# SKA1 - G/L Account Master (Chart of Accounts) - de lay BILKT
SKA1_FIELDS = ['KTOPL', 'SAKNR', 'BILKT']


def get_onrks_data(
    sap: SAPClient,
    kokrs: str,
    kostl_from: str = '',
    kostl_to: str = '',
) -> list[dict]:
    """
    Lay ONRKS (Object Number Index, Cost Center).
    
    Tuong duong ABAP SELECT_ONRKS_RTN trong ZRFV0010:
        SELECT OBJNR KOSTL FROM ONRKS
        WHERE KOKRS = PA-BUKRS  (V010: KOKRS=BUKRS)
        AND   KOSTL IN PA-KOSTL.
    
    Args:
        sap: SAPClient instance
        kokrs: Controlling Area (= BUKRS trong V010)
        kostl_from/to: Cost Center range (SELECT-OPTIONS semantics)
    
    Returns:
        List[dict] voi OBJNR, KOSTL, KOKRS
    """
    builder = WhereConditionBuilder()
    conditions = [builder.eq('KOKRS', [kokrs])]
    
    # KOSTL filter theo SELECT-OPTIONS semantics
    if kostl_from and kostl_to:
        if kostl_from == kostl_to:
            conditions.append(builder.eq('KOSTL', [kostl_from]))
        else:
            conditions.append(builder.compare('KOSTL', '>=', kostl_from))
            conditions.append(builder.compare('KOSTL', '<=', kostl_to))
    elif kostl_from:
        conditions.append(builder.eq('KOSTL', [kostl_from]))
    elif kostl_to:
        conditions.append(builder.eq('KOSTL', [kostl_to]))
    
    where = builder.merge(conditions)
    rows = sap.read_table('ONRKS', ONRKS_FIELDS, where=where)
    log.info(f"ONRKS loaded: {len(rows)} object-cost center mappings")
    return rows


def get_cosp_data(
    sap: SAPClient,
    objnr_list: list[str],
    gjahr: str,
    lednr: str = '00',
    wrttp: str = '04',
    versn: str = '000',
    vrgng: str = 'COIN',
) -> list[dict]:
    """
    Lay COSP (External Postings) cho list OBJNR + nam tai chinh.
    
    Tuong duong ABAP SELECT_COSP_RTN:
        SELECT ... FROM COSP
        FOR ALL ENTRIES IN ONRKS_TAB
        WHERE OBJNR = ONRKS_TAB-OBJNR
        AND   LEDNR = PA-LEDSP AND VERSN = PA-VERSP
        AND   WRTTP = PA-WRTSP AND GJAHR = PA-GJAHR
        AND   VRGNG = PA-VRGSP.
    
    Args:
        sap: SAPClient instance
        objnr_list: List Object Numbers (tu ONRKS)
        gjahr: Fiscal Year (string format '2026')
        lednr/wrttp/versn/vrgng: Filter parameters (defaults match PA-LEDSP etc.)
    
    Returns:
        List[dict] voi OBJNR, KSTAR, VRGNG, WKG001..WKG012 da parse Decimal.
    """
    if not objnr_list:
        return []
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('GJAHR', [gjahr]),
        builder.eq('LEDNR', [lednr]),
        builder.eq('WRTTP', [wrttp]),
        builder.eq('VERSN', [versn]),
        builder.eq('VRGNG', [vrgng]),
    ]
    
    # Batch OBJNR (tranh OPTIONS overflow 512 chars)
    BATCH_OBJNR = 30
    all_rows = []
    
    if len(objnr_list) <= BATCH_OBJNR:
        conditions = base_conditions + [builder.eq('OBJNR', objnr_list)]
        where = builder.merge(conditions)
        all_rows = sap.read_table('COSP', COSP_FIELDS, where=where)
    else:
        for i in range(0, len(objnr_list), BATCH_OBJNR):
            batch = objnr_list[i:i + BATCH_OBJNR]
            conditions = base_conditions + [builder.eq('OBJNR', batch)]
            where = builder.merge(conditions)
            chunk = sap.read_table('COSP', COSP_FIELDS, where=where)
            all_rows.extend(chunk)
        log.info(
            f"COSP batched: {len(objnr_list)} OBJNRs in "
            f"{(len(objnr_list) + BATCH_OBJNR - 1) // BATCH_OBJNR} batches, "
            f"got {len(all_rows)} rows"
        )
    
    # Parse WKG fields to Decimal
    for row in all_rows:
        for f in COSP_FIELDS_WKG:
            row[f] = _parse_decimal(row.get(f, ''))
    
    return all_rows


def get_coss_data(
    sap: SAPClient,
    objnr_list: list[str],
    gjahr: str,
    lednr: str = '00',
    wrttp: str = '04',
    versn: str = '000',
    vrgng: str = 'RKIV',
) -> list[dict]:
    """
    Lay COSS (Internal Postings) cho list OBJNR + nam tai chinh.
    
    Tuong duong ABAP SELECT_COSS_RTN (giong COSP nhung VRGNG='RKIV').
    
    Args:
        Same as get_cosp_data() but default vrgng='RKIV'.
    
    Returns:
        List[dict] voi OBJNR, KSTAR, VRGNG, WKG001..WKG012 da parse Decimal.
    """
    if not objnr_list:
        return []
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('GJAHR', [gjahr]),
        builder.eq('LEDNR', [lednr]),
        builder.eq('WRTTP', [wrttp]),
        builder.eq('VERSN', [versn]),
        builder.eq('VRGNG', [vrgng]),
    ]
    
    BATCH_OBJNR = 30
    all_rows = []
    
    if len(objnr_list) <= BATCH_OBJNR:
        conditions = base_conditions + [builder.eq('OBJNR', objnr_list)]
        where = builder.merge(conditions)
        all_rows = sap.read_table('COSS', COSS_FIELDS, where=where)
    else:
        for i in range(0, len(objnr_list), BATCH_OBJNR):
            batch = objnr_list[i:i + BATCH_OBJNR]
            conditions = base_conditions + [builder.eq('OBJNR', batch)]
            where = builder.merge(conditions)
            chunk = sap.read_table('COSS', COSS_FIELDS, where=where)
            all_rows.extend(chunk)
        log.info(
            f"COSS batched: {len(objnr_list)} OBJNRs in "
            f"{(len(objnr_list) + BATCH_OBJNR - 1) // BATCH_OBJNR} batches, "
            f"got {len(all_rows)} rows"
        )
    
    # Parse WKG fields to Decimal
    for row in all_rows:
        for f in COSS_FIELDS_WKG:
            row[f] = _parse_decimal(row.get(f, ''))
    
    return all_rows


def get_cskt_data(
    sap: SAPClient,
    kokrs: str,
    kostl_list: list[str],
    datbi_min: str = '',
    spras: str = 'E',
) -> list[dict]:
    """
    Lay Cost Center Texts (KTEXT).
    
    Tuong duong ABAP SELECT_CSKT_RTN:
        SELECT ... FROM CSKT
        WHERE SPRAS = SY-LANGU
        AND   KOKRS = PA-BUKRS
        AND   KOSTL = KOSTL_TAB-KOSTL
        AND   DATBI >= WKG-DATUM.
    
    Args:
        sap: SAPClient instance
        kokrs: Controlling Area (= BUKRS in V010)
        kostl_list: List Cost Centers
        datbi_min: DATBI >= this date (YYYYMMDD)
        spras: Language (default 'E')
    
    Returns:
        List[dict] voi SPRAS, KOKRS, KOSTL, DATBI, KTEXT
        Caller can sort + dedupe theo KOSTL (keep latest DATBI).
    """
    if not kostl_list:
        return []
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('SPRAS', [spras]),
        builder.eq('KOKRS', [kokrs]),
    ]
    if datbi_min:
        base_conditions.append(builder.compare('DATBI', '>=', datbi_min))
    
    BATCH = 30
    all_rows = []
    
    if len(kostl_list) <= BATCH:
        conditions = base_conditions + [builder.eq('KOSTL', kostl_list)]
        where = builder.merge(conditions)
        all_rows = sap.read_table('CSKT', CSKT_FIELDS, where=where)
    else:
        for i in range(0, len(kostl_list), BATCH):
            batch = kostl_list[i:i + BATCH]
            conditions = base_conditions + [builder.eq('KOSTL', batch)]
            where = builder.merge(conditions)
            chunk = sap.read_table('CSKT', CSKT_FIELDS, where=where)
            all_rows.extend(chunk)
    
    log.info(f"CSKT loaded: {len(all_rows)} cost center texts")
    return all_rows


def get_ska1_bilkt(
    sap: SAPClient,
    ktopl: str,
    saknr_list: list[str],
) -> dict[str, str]:
    """
    Lay BILKT (Group Account Number) tu SKA1 cho list KSTAR (= SAKNR).
    
    Tuong duong ABAP trong EDIT_DATA_RTN:
        SELECT SINGLE BILKT FROM SKA1
        WHERE KTOPL = PA-KTOPL
        AND   SAKNR = CO_DATA_REC-KSTAR.
    
    Used to convert Company Account Number -> Group Account Number.
    
    Args:
        sap: SAPClient instance
        ktopl: Chart of Accounts (e.g. 'PCV')
        saknr_list: List G/L Account numbers (= KSTAR from CO)
    
    Returns:
        dict {saknr: bilkt}. Neu BILKT empty/blank thi caller giu SAKNR original.
    """
    if not saknr_list or not ktopl:
        return {}
    
    saknr_list = list(set(saknr_list))  # dedupe
    builder = WhereConditionBuilder()
    
    BATCH = 30
    all_rows = []
    for i in range(0, len(saknr_list), BATCH):
        batch = saknr_list[i:i + BATCH]
        conditions = [
            builder.eq('KTOPL', [ktopl]),
            builder.eq('SAKNR', batch),
        ]
        where = builder.merge(conditions)
        chunk = sap.read_table('SKA1', SKA1_FIELDS, where=where)
        all_rows.extend(chunk)
    
    result = {}
    for r in all_rows:
        saknr = r.get('SAKNR', '').strip()
        bilkt = r.get('BILKT', '').strip()
        if saknr and bilkt:
            result[saknr] = bilkt
    
    log.info(f"SKA1 BILKT mapping loaded: {len(result)} accounts")
    return result
# =============================================================================
# SECTION 12: ZRFV0011 - EXPENSE DETAIL LIST (PCA) DATA
# =============================================================================
#
# Functions de support Profit Center Accounting report (ZFV011).
# Tuong duong ABAP ZRFV0011 SELECT_GLPCT_RTN + SELECT_CEPCT_RTN.
#
# Differences with ZFV010 (CCA):
#   - GLPCT (EC-PCA Totals Table) thay vi COSP+COSS+ONRKS
#   - CEPCT (Profit Center Texts) thay vi CSKT (Cost Center Texts)
#   - PRCTR thay vi KOSTL
#   - Period filter qua HSL01..HSL12 fields (giong COSP), khong dung MONAT range
#
# =============================================================================


# GLPCT field structure (PCA Expense Detail - dung HSL fields va RHOART filter)
# Khac voi GLPCT_FIELDS o Section 6 (ZRFV0002 dung MSL fields voi RACCT=SPACE)
GLPCT_PCA_FIELDS_KEY = ['RLDNR', 'RRCTY', 'RVERS', 'RYEAR', 'RPMAX']
GLPCT_PCA_FIELDS_DIM = ['RPRCTR', 'RHOART', 'RFAREA', 'KOKRS', 'RACCT']
GLPCT_PCA_FIELDS_HSL = [f'HSL{i:02d}' for i in range(1, 13)]   # HSL01..HSL12
GLPCT_PCA_FIELDS = GLPCT_PCA_FIELDS_KEY + GLPCT_PCA_FIELDS_DIM + GLPCT_PCA_FIELDS_HSL


# CEPCT field structure
CEPCT_FIELDS = ['SPRAS', 'PRCTR', 'DATBI', 'KOKRS', 'KTEXT']


def get_glpct_pca_data(
    sap: 'SAPClient',
    kokrs: str,
    gjahr: str,
    monat_from: int,
    monat_to: int,
    prctr_from: str = '',
    prctr_to: str = '',
    rldnr: str = '8A',
    rrcty: str = '0',
    rvers: str = '000',
    rpmax: str = '016',
    hoart_from: str = '01',
    hoart_to: str = '99',
) -> list[dict]:
    """
    Lay GLPCT (EC-PCA: Totals Table) cho Profit Center Accounting.
    
    Tuong duong ABAP ZRFV0011 SELECT_GLPCT_RTN:
        SELECT RLDNR ... HSL01-HSL12
        FROM GLPCT
        WHERE RLDNR  = PA-RLDNR  (default '8A')
        AND   RRCTY IN PA-RRCTY  (default '0')
        AND   RVERS  = PA-RVERS  (default '000')
        AND   RYEAR  = PA-GJAHR
        AND   RPMAX  = PA-RPMAX  (default '016')
        AND   KOKRS  = PA-BUKRS.
        DELETE WHERE NOT RPRCTR IN PA-PRCTR
                  OR NOT RHOART IN PA-HOART.
    
    Sau khi load, sum HSL01-HSL12 trong PA-MONAT range cho moi (RPRCTR, RACCT).
    
    Args:
        sap: SAPClient instance
        kokrs: Controlling Area (= BUKRS, vd 'V010')
        gjahr: Fiscal Year (vd '2026')
        monat_from/monat_to: Period range (1-12)
        prctr_from/prctr_to: Profit Center range filter (empty = all)
        rldnr: Ledger (default '8A' theo ABAP)
        rrcty: Record Type (default '0' = Actual)
        rvers: Version (default '000')
        rpmax: Period (default '016')
        hoart_from/hoart_to: Type of origin range (default '01'-'99')
    
    Returns:
        List[dict] voi:
          - RPRCTR, RACCT, RHOART
          - AMOUNT: Decimal = sum cua HSL fields trong period range
        Chi tra ve rows co AMOUNT != 0 (giong ABAP WKL-EXIST check).
    """
    builder = WhereConditionBuilder()
    
    # Build WHERE conditions
    conditions = [
        builder.eq('RLDNR', [rldnr]),
        builder.eq('RVERS', [rvers]),
        builder.eq('RYEAR', [gjahr]),
        builder.eq('RPMAX', [rpmax]),
        builder.eq('KOKRS', [kokrs]),
    ]
    
    # RRCTY: ABAP uses SELECT-OPTIONS, but typically single value '0'
    if rrcty:
        conditions.append(builder.eq('RRCTY', [rrcty]))
    
    where = builder.merge(conditions)
    
    rows = sap.read_table('GLPCT', GLPCT_PCA_FIELDS, where=where)
    
    # Filter PRCTR range (Python-side, like ABAP DELETE WHERE NOT IN)
    if prctr_from or prctr_to:
        filtered = []
        for r in rows:
            prctr = r.get('RPRCTR', '').strip()
            if prctr_from and prctr < prctr_from:
                continue
            if prctr_to and prctr > prctr_to:
                continue
            filtered.append(r)
        rows = filtered
    
    # Filter HOART range
    filtered_hoart = []
    for r in rows:
        hoart = r.get('RHOART', '').strip()
        if hoart_from and hoart < hoart_from:
            continue
        if hoart_to and hoart > hoart_to:
            continue
        filtered_hoart.append(r)
    rows = filtered_hoart
    
    # Parse + sum HSL fields trong period range
    result = []
    for r in rows:
        amount = Decimal('0')
        has_value = False
        for period in range(monat_from, monat_to + 1):
            field = f'HSL{period:02d}'
            val = _parse_decimal(r.get(field, ''))
            amount += val
            if val != 0:
                has_value = True
        
        # ABAP: CHECK NOT WKL-EXIST IS INITIAL.
        # Chi giu rows co amount khac 0 (it nhat 1 period co value)
        if not has_value:
            continue
        
        result.append({
            'RPRCTR': r.get('RPRCTR', '').strip(),
            'RACCT': r.get('RACCT', '').strip(),
            'RHOART': r.get('RHOART', '').strip(),
            'AMOUNT': amount,
        })
    
    log.info(
        f"GLPCT loaded: {len(rows)} raw rows, {len(result)} non-zero (period {monat_from}-{monat_to})"
    )
    return result


def get_cepct_data(
    sap: 'SAPClient',
    kokrs: str,
    prctr_list: list[str],
    datbi_min: str,
    spras: str = 'E',
) -> list[dict]:
    """
    Lay CEPCT (Texts for Profit Center Master Data).
    
    Tuong duong ABAP SELECT_CEPCT_RTN:
        SELECT SPRAS PRCTR DATBI KOKRS KTEXT
        FROM CEPCT
        FOR ALL ENTRIES IN PRCTR_TAB
        WHERE SPRAS = SY-LANGU
        AND   PRCTR = PRCTR_TAB-PRCTR
        AND   DATBI >= WKG-DATUM
        AND   KOKRS = PA-BUKRS.
    
    Args:
        sap: SAPClient instance
        kokrs: Controlling Area (= BUKRS, vd 'V010')
        prctr_list: List of unique Profit Centers (sau khi truncate PRLEN)
        datbi_min: Minimum DATBI date (YYYYMMDD format, = last day of period)
        spras: Language (default 'E' = English)
    
    Returns:
        List[dict] voi PRCTR (raw, 10-char), DATBI, KTEXT.
        Caller phai dedupe theo truncated PRCTR + keep latest DATBI.
    """
    if not prctr_list:
        return []
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('SPRAS', [spras]),
        builder.eq('KOKRS', [kokrs]),
    ]
    if datbi_min:
        base_conditions.append(builder.compare('DATBI', '>=', datbi_min))
    
    # Batch PRCTR (tranh OPTIONS overflow)
    BATCH_PRCTR = 30
    all_rows = []
    
    if len(prctr_list) <= BATCH_PRCTR:
        conditions = base_conditions + [builder.eq('PRCTR', prctr_list)]
        where = builder.merge(conditions)
        all_rows = sap.read_table('CEPCT', CEPCT_FIELDS, where=where)
    else:
        for i in range(0, len(prctr_list), BATCH_PRCTR):
            batch = prctr_list[i:i + BATCH_PRCTR]
            conditions = base_conditions + [builder.eq('PRCTR', batch)]
            where = builder.merge(conditions)
            chunk = sap.read_table('CEPCT', CEPCT_FIELDS, where=where)
            all_rows.extend(chunk)
        log.info(
            f"CEPCT batched: {len(prctr_list)} PRCTRs in "
            f"{(len(prctr_list) + BATCH_PRCTR - 1) // BATCH_PRCTR} batches, "
            f"got {len(all_rows)} rows"
        )
    
    log.info(f"CEPCT loaded: {len(all_rows)} profit center texts")
    return all_rows
# =============================================================================
# SECTION 13: ZRFV0012 - PROFIT CENTER INCREASE AND DECREASE LIST DATA
# =============================================================================
#
# Functions ho tro Profit Center Increase/Decrease report (ZFV012).
# Tuong duong ABAP ZRFV0012 - bao cao ma tran:
#   - Cot: Profit Center Group hierarchy + Profit Center (max 6/page)
#   - Hang: Account Group (Position rows trong FS Version)
#   - Cell: amount + ratio (% Production hoac % Sales)
#
# Khac biet voi ZFV011:
#   - Can lay Profit Center Group hierarchy tu SETHEADER/SETNODE/SETLEAF
#   - Can lay ca HSL fields (amounts) va MSL fields (production qty)
#   - Can lay TKA02 (Controlling Area mapping)
#   - FS Version filter chi giu Position nodes (P type) - khong giu Accounts
#
# =============================================================================


# SETHEADER - Header info cho Group (top-level)
SETHEADER_FIELDS = ['SETCLASS', 'SUBCLASS', 'SETNAME']

# SETHEADERT - Group description (multi-language)
SETHEADERT_FIELDS = ['SETCLASS', 'SUBCLASS', 'SETNAME', 'LANGU', 'DESCRIPT']

# SETNODE - Group hierarchy (parent-child relationship between groups)
SETNODE_FIELDS = [
    'SETCLASS',       # 0106 = Profit Center Group
    'SUBCLASS',       # Controlling Area
    'SETNAME',        # Parent group name
    'LINEID',         # Line counter
    'SUBSETCLS',      # Child group SETCLASS
    'SUBSETSCLS',     # Child group SUBCLASS
    'SUBSETNAME',     # Child group SETNAME
]

# SETLEAF - Group values (Profit Center intervals)
SETLEAF_FIELDS = [
    'SETCLASS',       # 0106
    'SUBCLASS',       # Controlling Area
    'SETNAME',        # Group name
    'LINEID',         # Line counter
    'VALSIGN',        # I = include, E = exclude
    'VALOPTION',      # EQ, BT, ...
    'VALFROM',        # Profit Center from
    'VALTO',          # Profit Center to (range)
]

# TKA02 - Controlling Area Assignment (BUKRS -> KOKRS)
TKA02_FIELDS = ['BUKRS', 'GSBER', 'KOKRS']

# CEPC - Profit Center Master (for ZFV012 - need DATAB validity check)
CEPC_FULL_FIELDS = ['PRCTR', 'DATBI', 'DATAB', 'KOKRS']


def get_tka02_kokrs(sap: 'SAPClient', bukrs: str) -> str:
    """
    Lay Controlling Area (KOKRS) cua 1 Company Code.
    
    Tuong duong ABAP:
        SELECT SINGLE KOKRS FROM TKA02 WHERE BUKRS = PA-BUKRS.
    
    Trong V010 convention: KOKRS = BUKRS = 'V010', nhung doi voi cac
    company codes khac, KOKRS co the khac.
    
    Returns:
        KOKRS string. Fallback ve bukrs neu khong tim duoc (V010 convention).
    """
    builder = WhereConditionBuilder()
    where = builder.eq('BUKRS', [bukrs])
    rows = sap.read_table('TKA02', TKA02_FIELDS, where=where)
    
    if rows:
        kokrs = rows[0].get('KOKRS', '').strip()
        if kokrs:
            log.info(f"TKA02: BUKRS={bukrs} -> KOKRS={kokrs}")
            return kokrs
    
    log.warning(f"TKA02: BUKRS={bukrs} khong tim duoc KOKRS, fallback = bukrs")
    return bukrs


def get_set_group_description(
    sap: 'SAPClient',
    setclass: str,
    subclass: str,
    setname: str,
    spras: str = 'E',
) -> str:
    """
    Lay description cua 1 Group node tu SETHEADERT.
    
    Tuong duong ABAP COLUMN_GET_RTN khi read NODES_TAB.
    """
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('SETCLASS', [setclass]),
        builder.eq('SUBCLASS', [subclass]),
        builder.eq('SETNAME', [setname]),
        builder.eq('LANGU', [spras]),
    ]
    where = builder.merge(conditions)
    rows = sap.read_table('SETHEADERT', SETHEADERT_FIELDS, where=where)
    
    if rows:
        return rows[0].get('DESCRIPT', '').strip()
    return ''


def get_set_all_descriptions(
    sap: 'SAPClient',
    setclass: str,
    subclass: str,
    spras: str = 'E',
) -> dict[str, str]:
    """
    Lay description cua TAT CA groups trong 1 SETCLASS+SUBCLASS (1 query).
    
    Returns:
        dict {setname: description}
    """
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('SETCLASS', [setclass]),
        builder.eq('SUBCLASS', [subclass]),
        builder.eq('LANGU', [spras]),
    ]
    where = builder.merge(conditions)
    rows = sap.read_table('SETHEADERT', SETHEADERT_FIELDS, where=where)
    
    result = {}
    for r in rows:
        name = r.get('SETNAME', '').strip()
        desc = r.get('DESCRIPT', '').strip()
        if name:
            result[name] = desc
    
    log.info(f"SETHEADERT loaded: {len(result)} group descriptions "
             f"(setclass={setclass}, subclass={subclass})")
    return result


def load_profit_center_hierarchy(
    sap: 'SAPClient',
    kokrs: str,
    setname: str,
    setclass: str = '0106',
    spras: str = 'E',
) -> dict:
    """
    Load cay Profit Center Group hierarchy.
    
    Tuong duong ABAP CREATE_TREEINFO_PRCTR_RTN nhung dung SETNODE+SETLEAF
    thay vi BAPI_PROFITCENTERGRP_GETDETAIL.
    
    Args:
        sap: SAPClient
        kokrs: Controlling Area
        setname: Root group name (vd 'PCV')
        setclass: '0106' = Profit Center Group
        spras: Language code
    
    Returns:
        dict voi:
          'root': str - root group name
          'descriptions': dict {setname: description}
          'children': dict {parent_setname: [child_setname, ...]}
            (parent -> list of child SETNAMEs theo thu tu LINEID)
          'leaves': dict {setname: [(valfrom, valto), ...]}
            (group -> list of PRCTR intervals)
    """
    builder = WhereConditionBuilder()
    
    # 1. Load TAT CA SETNODE cho SETCLASS+SUBCLASS (de co ca cay con)
    node_conditions = [
        builder.eq('SETCLASS', [setclass]),
        builder.eq('SUBCLASS', [kokrs]),
    ]
    node_where = builder.merge(node_conditions)
    node_rows = sap.read_table('SETNODE', SETNODE_FIELDS, where=node_where)
    
    # Build map: parent_setname -> [(lineid, child_setname), ...]
    children: dict[str, list[tuple[int, str]]] = {}
    for r in node_rows:
        parent = r.get('SETNAME', '').strip()
        child = r.get('SUBSETNAME', '').strip()
        lineid_str = r.get('LINEID', '').strip()
        try:
            lineid = int(lineid_str) if lineid_str else 0
        except ValueError:
            lineid = 0
        if parent and child:
            children.setdefault(parent, []).append((lineid, child))
    
    # Sort children by LINEID (thu tu trong cay)
    children_sorted: dict[str, list[str]] = {}
    for parent, lst in children.items():
        lst.sort(key=lambda x: x[0])
        children_sorted[parent] = [name for _, name in lst]
    
    log.info(f"SETNODE: {len(node_rows)} parent-child edges, "
             f"{len(children_sorted)} parents have children")
    
    # 2. Load TAT CA SETLEAF (PC intervals)
    leaf_conditions = [
        builder.eq('SETCLASS', [setclass]),
        builder.eq('SUBCLASS', [kokrs]),
    ]
    leaf_where = builder.merge(leaf_conditions)
    leaf_rows = sap.read_table('SETLEAF', SETLEAF_FIELDS, where=leaf_where)
    
    # SAP BAPI_PROFITCENTERGRP_GETDETAIL tra VALUES_TAB theo LINEID order
    # de _expand_leaves giu dung thu tu user setup trong SAP master.
    leaf_rows.sort(key=lambda r: (
        r.get('SETNAME', '').strip(),
        int(r.get('LINEID', '0') or '0'),
    ))
    
    leaves: dict[str, list[tuple[str, str]]] = {}
    for r in leaf_rows:
        gname = r.get('SETNAME', '').strip()
        valfrom = r.get('VALFROM', '').strip()
        valto = r.get('VALTO', '').strip()
        valsign = r.get('VALSIGN', '').strip()
        valoption = r.get('VALOPTION', '').strip()
        
        # Chi xu ly INCLUDE (I), bo qua EXCLUDE (E) cho don gian
        if valsign and valsign != 'I':
            continue
        
        if gname and valfrom:
            # Neu VALOPTION khong phai BT (range), thi valto = valfrom
            if valoption != 'BT' or not valto:
                valto = valfrom
            leaves.setdefault(gname, []).append((valfrom, valto))
    
    log.info(f"SETLEAF: {len(leaf_rows)} leaf rows, "
             f"{len(leaves)} groups have PC intervals")
    
    # 3. Load descriptions (1 query cho tat ca groups)
    descriptions = get_set_all_descriptions(sap, setclass, kokrs, spras)
    
    return {
        'root': setname,
        'descriptions': descriptions,
        'children': children_sorted,
        'leaves': leaves,
    }


# -----------------------------------------------------------------------------
# GLPCT data lay ca HSL va MSL fields (cho ZRFV0012)
# -----------------------------------------------------------------------------

GLPCT_FULL_FIELDS_KEY = ['RLDNR', 'RRCTY', 'RVERS', 'RYEAR']
GLPCT_FULL_FIELDS_DIM = ['RBUKRS', 'RPRCTR', 'KOKRS', 'RACCT', 'STAGR']
GLPCT_FULL_FIELDS_HSL = [f'HSL{i:02d}' for i in range(1, 13)]
GLPCT_FULL_FIELDS_MSL = [f'MSL{i:02d}' for i in range(1, 13)]
GLPCT_FULL_FIELDS = (
    GLPCT_FULL_FIELDS_KEY + GLPCT_FULL_FIELDS_DIM +
    GLPCT_FULL_FIELDS_HSL + GLPCT_FULL_FIELDS_MSL
)


def get_glpct_full_data(
    sap: 'SAPClient',
    kokrs: str,
    bukrs: str,
    gjahr: str,
    monat_from: int,
    monat_to: int,
    rldnr: str = '8A',
    rrcty: str = '0',
    rvers: str = '000',
    stagr: str = 'A000',
) -> list[dict]:
    """
    Lay GLPCT (full: ca HSL va MSL) cho ZFV012.
    
    Tuong duong ABAP ZRFV0012 SELECT_GLPCT_RTN:
        SELECT ... FROM GLPCT
        WHERE RLDNR  = PA-RLDNR  (default '8A')
        AND   RRCTY  = PA-RRCTY  (default '0')
        AND   RVERS  = PA-RVERS  (default '000')
        AND   RYEAR  = PA-RYEAR
        AND   RBUKRS IN PA-BUKR1
        AND   KOKRS  = TKA02_BUKR1_TAB-KOKRS.
    
    Returns:
        List[dict] voi:
          - RBUKRS, RPRCTR, KOKRS, RACCT, STAGR (key)
          - AMOUNT_HSL: Decimal = sum HSL01..HSL12 trong [monat_from..monat_to]
          - AMOUNT_MSL: Decimal = sum MSL01..MSL12 trong [monat_from..monat_to]
    """
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('RLDNR', [rldnr]),
        builder.eq('RRCTY', [rrcty]),
        builder.eq('RVERS', [rvers]),
        builder.eq('RYEAR', [gjahr]),
        builder.eq('RBUKRS', [bukrs]),
        builder.eq('KOKRS', [kokrs]),
    ]
    where = builder.merge(conditions)
    
    rows = sap.read_table('GLPCT', GLPCT_FULL_FIELDS, where=where)
    
    result = []
    for r in rows:
        amount_hsl = Decimal('0')
        amount_msl = Decimal('0')
        for period in range(monat_from, monat_to + 1):
            amount_hsl += _parse_decimal(r.get(f'HSL{period:02d}', ''))
            amount_msl += _parse_decimal(r.get(f'MSL{period:02d}', ''))
        
        # Chi giu rows co ca HSL hoac MSL khac 0
        if amount_hsl == 0 and amount_msl == 0:
            continue
        
        result.append({
            'RBUKRS': r.get('RBUKRS', '').strip(),
            'RPRCTR': r.get('RPRCTR', '').strip(),
            'KOKRS': r.get('KOKRS', '').strip(),
            'RACCT': r.get('RACCT', '').strip(),
            'STAGR': r.get('STAGR', '').strip(),
            'AMOUNT_HSL': amount_hsl,
            'AMOUNT_MSL': amount_msl,
        })
    
    log.info(
        f"GLPCT (full) loaded: {len(rows)} raw rows, {len(result)} non-zero "
        f"(period {monat_from}-{monat_to})"
    )
    return result


def get_cepc_for_groups(
    sap: 'SAPClient',
    kokrs: str,
    valid_from: str,
    valid_to: str,
) -> list[dict]:
    """
    Lay TAT CA Profit Center master (CEPC) trong 1 KOKRS, filter validity range.
    
    Tuong duong ABAP SELECT_CEPC_RTN:
        SELECT PRCTR DATBI KOKRS DATAB
        FROM CEPC
        WHERE PRCTR BETWEEN PAR_REC-VALFROM AND PAR_REC-VALTO
        AND   KOKRS = TKA02_BUKR1_REC-KOKRS.
        
        IF ( WKG-DATES BETWEEN W_CEPC_REC-DATAB AND W_CEPC_REC-DATBI )
        OR ( WKG-DATEE BETWEEN W_CEPC_REC-DATAB AND W_CEPC_REC-DATBI )
        OR ( WKG-DATES <= W_CEPC_REC-DATAB AND W_CEPC_REC-DATBI <= WKG-DATEE ).
            APPEND W_CEPC_REC TO CEPC_TAB.
    
    Args:
        valid_from: First day of period (YYYYMMDD)
        valid_to: Last day of period (YYYYMMDD)
    
    Returns:
        List[dict] CEPC records co validity overlap voi period.
    """
    builder = WhereConditionBuilder()
    where = builder.eq('KOKRS', [kokrs])
    
    rows = sap.read_table('CEPC', CEPC_FULL_FIELDS, where=where)
    
    # Filter validity overlap voi [valid_from..valid_to]
    # ABAP logic:
    #   - dates in [datab..datbi]
    #   - dates < datab AND datbi <= dates_end
    #   - dates_end in [datab..datbi]
    filtered = []
    seen_prctr = set()
    for r in rows:
        prctr = r.get('PRCTR', '').strip()
        datbi = r.get('DATBI', '').strip()
        datab = r.get('DATAB', '').strip()
        
        if not prctr:
            continue
        if not datab or not datbi:
            continue
        
        # Check validity overlap
        overlap = (
            (datab <= valid_from <= datbi) or
            (datab <= valid_to <= datbi) or
            (valid_from <= datab and datbi <= valid_to)
        )
        if not overlap:
            continue
        
        # Dedupe theo PRCTR (giu latest DATBI - sort done by SAP)
        if prctr in seen_prctr:
            continue
        seen_prctr.add(prctr)
        
        filtered.append({
            'PRCTR': prctr,
            'DATBI': datbi,
            'DATAB': datab,
            'KOKRS': r.get('KOKRS', '').strip(),
        })
    
    # Sort by PRCTR
    filtered.sort(key=lambda x: x['PRCTR'])
    log.info(f"CEPC valid in period: {len(filtered)} unique PCs "
             f"(from {len(rows)} raw, kokrs={kokrs})")
    return filtered


# =============================================================================
# 14. ZRFV0015 ASSET PROOF LIST - Data loaders
# =============================================================================
#
# ABAP source: ZRFV0015 dung Logical Database ADA. Tables can load:
#   - ANLAV  : Asset reporting view (ANLA + KOSTL + ORD41-44 + leasing fields)
#   - ANLV   : Insurance data (VSART)
#   - ANLB   : Depreciation terms (per dep area: 01=SRV, 30=PCV)
#   - ANEK   : Document header asset posting (proof list mode only)
#   - ANEPV  : Asset line items (ANEP + ANEA + ANEK)  (proof list mode only)
#   - T093B  : Company code-related depreciation area specs
#   - TABWT  : Asset transaction type texts
#   - BKPF   : Document reverse info (STBLG)
#   - LFA1+ADRC: Vendor names (re-uses get_lfa1_adrnr + get_adrc_name1 from Section 10)
#
# CONFLICT AVOIDANCE:
#   Section 8 da co: ANLA_FIELDS, LFA1_FIELDS, get_anla_data
#   Section 10 da co: ANLV_FIELDS, ANLB_FIELDS, T093B_FIELDS, get_anlv_data,
#                     get_anlb_data, get_t093b_currency, get_lfa1_adrnr, get_adrc_name1
#
#   Section 14 dung suffix '_ZFV015' cho cac names co conflict:
#     - ANLV_FIELDS_ZFV015, ANLB_FIELDS_ZFV015 (re-use T093B_FIELDS + LFA1_FIELDS)
#     - get_anlv_data_zfv015, get_anlb_data_zfv015, get_t093b_data_zfv015
#   ANLAV/ANEK/ANEPV/TABWT/BKPF_ASSET la ten moi - khong xung dot.
# =============================================================================


# ----- ANLA fields cho ZFV015 (thay cho ANLAV view) -------------------------
# ANLAV la VIEW (structure-level) trong nhieu SAP system - khong phai physical
# table - nen RFC_READ_TABLE bao TABLE_NOT_AVAILABLE.
# 
# Solution: Query truc tiep ANLA (physical) + join ANLZ cho KOSTL/STORT.
# Section 8 da co ANLA_FIELDS (4 fields), Section 10 da co ANLA_FULL_FIELDS
# (10 fields). Section 14 dung ten rieng voi nhieu fields hon cho asset proof.

# CORE fields - chac chan co trong moi system  
ANLA_FIELDS_ZFV015_CORE = [
    'BUKRS',          # Company Code
    'ANLN1',          # Main Asset Number
    'ANLN2',          # Asset Subnumber
    'ANLKL',          # Asset class
    'AKTIV',          # Capitalization date
    'TXT50',          # Asset description 1
    'TXA50',          # Asset description 2
    'INVNR',          # Inventory number
    'MENGE',          # Quantity
    'MEINS',          # Base Unit of Measure
    'LIFNR',          # Vendor
]

# OPTIONAL fields - probe one-by-one (co the khong ton tai trong moi system)
ANLA_FIELDS_ZFV015_OPTIONAL = [
    'INVZU',          # Supplementary inventory spec
    'GPLAB',          # Planned retirement date
    'BSTDT',          # Asset purchase order date
    'ORD41',          # Evaluation group 1
    'ORD42',          # Evaluation group 2
    'ORD43',          # Evaluation group 3
    'ORD44',          # Evaluation group 4
    'GDLGRP',         # Evaluation group 5
    'IZWEK',          # Reason for investment
    'HERST',          # Manufacturer
    'XAFABCH',        # Asset acquired used flag
    'TYPBZ',          # Asset type name
    'VMGLI',          # Property classification key
    'XSTIL',          # Shutdown indicator
    # Leasing fields
    'LEAFI',          # Leasing company
    'LVTNR',          # Leasing agreement number
    'LVDAT',          # Leasing agreement date
    'LKDAT',          # Leasing agreement notice date
    'LEABG',          # Lease start date
    'LEART',          # Leasing type
    'LBASW',          # Leasing base value as new
    'LKAUF',          # Leased asset purchase price
    'LEANZ',          # Number of lease payments
    'LEGEB',          # Lease payment
    # Filter assets (deactivated/deleted)
    'DEAKT',          # Deactivation date
    'XLOEV',          # Deletion flag
]

# All ANLAV-equivalent fields (for compatibility - zfv0015.py expects these keys)
ANLAV_FIELDS = ANLA_FIELDS_ZFV015_CORE + ANLA_FIELDS_ZFV015_OPTIONAL + [
    'KOSTL', 'STORT', 'RAUMN', 'MSFAK',  # tu ANLZ
]

# ANLAV CORE (for compatibility) 
ANLAV_FIELDS_CORE = ANLA_FIELDS_ZFV015_CORE

# ----- ANLV: Insurance data (chi VSART cho ZFV015) --------------------------
# Section 10 da co ANLV_FIELDS (5 fields). Section 14 dung ten rieng.
ANLV_FIELDS_ZFV015 = ['BUKRS', 'ANLN1', 'ANLN2', 'VSART']

# ----- ANLB: Depreciation terms (cho ZFV015) --------------------------------
# Section 10 da co ANLB_FIELDS (8 fields). Section 14 dung ten rieng.
ANLB_FIELDS_ZFV015 = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'AFABE',          # Depreciation area (01=SRV, 30=PCV)
    'AFASL',          # Depreciation key
    'NDJAR',          # Useful life in years
    'NDPER',          # Useful life in periods
    'SCHRW',          # Asset scrap value
    'APROP',          # Variable dep. portion
]

# ----- ANEK: Document Header Asset Posting (proof list mode) ----------------
ANEK_FIELDS_CORE = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'GJAHR',          # Fiscal Year
    'LNRAN',          # Sequential number
    'MONAT',          # Fiscal Period
    'BZDAT',          # Asset value date
    'BUDAT',          # Posting Date
    'BLDAT',          # Document Date
    'BELNR',          # Accounting Document Number (co the empty cho transfer)
]

# Optional fields - probe rieng (co the khong ton tai trong moi SAP system)
ANEK_FIELDS_OPTIONAL = [
    'AWREF',          # Reference doc number (FI doc cho transfer transactions)
    'AWORG',          # Reference org (BUKRS+GJAHR cua FI doc)
]

# Full fields (for compat)
ANEK_FIELDS = ANEK_FIELDS_CORE + ANEK_FIELDS_OPTIONAL

# ----- ANEP + ANEA: Asset Line Items (proof list mode) ----------------------
# ANEPV la VIEW trong nhieu SAP system, khong RFC-readable. Thay bang query
# ANEP (transaction items) + ANEA (depreciation amounts) roi join.

# ANEP: Asset Line Items
ANEP_FIELDS = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'GJAHR',
    'LNRAN',
    'AFABE',          # Depreciation area
    'BWASL',          # Asset transaction type
    'ANBTR',          # Amount posted
    'BELNR',
]

# ANEA: Asset Depreciation Amounts (separate from ANEP)
ANEA_FIELDS = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'GJAHR',
    'LNRAN',
    'AFABE',
    'NAFAV',          # Proportional cum. ord. dep.
]

# Backwards-compatible name (zfv0015.py imports/expects 'ANEPV_FIELDS')
# Keep as combined fields list for compatibility, but actual queries use ANEP+ANEA
ANEPV_FIELDS = ANEP_FIELDS + ['NAFAV']

# ----- TABWT: Asset transaction types texts ----------------------------------
TABWT_FIELDS = ['SPRAS', 'BWASL', 'BWATXT']

# ----- BKPF for Asset reverse docs (chi can BUKRS,GJAHR,BELNR,STBLG) ---------
# Khong dung BKPF_FIELDS o Section 8 vi structure khac.
BKPF_ASSET_FIELDS = ['BUKRS', 'GJAHR', 'BELNR', 'STBLG']


def get_anlav_data(
    sap: SAPClient,
    bukrs: str,
    anlkl_list: list[str] = None,
) -> list[dict]:
    """
    Load asset data cho ZRFV0015 - thay the ANLAV view (khong RFC-readable trong
    nhieu SAP system, gay TABLE_NOT_AVAILABLE error).
    
    Strategy:
    1. Query ANLA (table thuc) voi CORE fields
    2. Probe OPTIONAL fields (batch + fallback per-field)
    3. Re-use get_anlz_data() tu Section 10 cho KOSTL/STORT/RAUMN
    4. Filter active assets (loai bo deactivated/deleted)
    
    Returns: list of dict with keys = ANLAV_FIELDS (compatible voi caller expectations).
    """
    builder = WhereConditionBuilder()
    conditions = [builder.eq('BUKRS', [bukrs])]
    if anlkl_list:
        conditions.append(builder.eq('ANLKL', anlkl_list))
    where = builder.merge(conditions)
    
    # Step 1: Load CORE fields tu ANLA
    rows = sap.read_table('ANLA', ANLA_FIELDS_ZFV015_CORE, where=where)
    log.info(f"ANLA core loaded for ZFV015: {len(rows)} assets (BUKRS={bukrs})")
    
    if not rows:
        return rows
    
    # Set default empty values cho moi fields ANLAV-equivalent
    row_index = {}
    for r in rows:
        key = (r.get('ANLN1', '').strip(), r.get('ANLN2', '').strip())
        row_index[key] = r
        for f in ANLAV_FIELDS:
            r.setdefault(f, '')
    
    # Step 2: Probe OPTIONAL ANLA fields - thu batch truoc
    try:
        opt_fields_with_key = ['ANLN1', 'ANLN2'] + ANLA_FIELDS_ZFV015_OPTIONAL
        opt_rows = sap.read_table('ANLA', opt_fields_with_key, where=where)
        for opt_r in opt_rows:
            key = (opt_r.get('ANLN1', '').strip(), opt_r.get('ANLN2', '').strip())
            if key in row_index:
                target = row_index[key]
                for fld in ANLA_FIELDS_ZFV015_OPTIONAL:
                    val = opt_r.get(fld, '')
                    if val:
                        target[fld] = val
        log.info(f"ANLA optional fields loaded together (batch)")
    except Exception as e:
        log.warning(f"ANLA optional batch failed: {str(e)[:100]} - probing one-by-one")
        # Fallback: probe tung field rieng le
        for opt_field in ANLA_FIELDS_ZFV015_OPTIONAL:
            try:
                opt_rows = sap.read_table(
                    'ANLA', ['ANLN1', 'ANLN2', opt_field], where=where
                )
                for opt_r in opt_rows:
                    key = (opt_r.get('ANLN1', '').strip(),
                           opt_r.get('ANLN2', '').strip())
                    if key in row_index and opt_r.get(opt_field, ''):
                        row_index[key][opt_field] = opt_r[opt_field]
            except Exception:
                log.warning(f"  ANLA field NOT available: {opt_field}")
    
    # Step 3: Load ANLZ - time-dependent allocation cho KOSTL/STORT/RAUMN
    # Re-use Section 10's get_anlz_data() function
    try:
        anlz_map = get_anlz_data(sap, bukrs)
        merged_count = 0
        for r in rows:
            key = (r.get('ANLN1', '').strip(), r.get('ANLN2', '').strip())
            anlz_rec = anlz_map.get(key)
            if anlz_rec:
                for fld in ('KOSTL', 'STORT', 'RAUMN'):
                    val = (anlz_rec.get(fld, '') or '').strip()
                    if val:
                        r[fld] = val
                merged_count += 1
        log.info(f"ANLZ merged into {merged_count}/{len(rows)} assets")
    except Exception as e:
        log.warning(f"ANLZ merge skipped: {str(e)[:100]}")
    
    # Step 4: Filter assets - chi skip XLOEV (deletion flag) la chac chan can loai
    # DEAKT (deactivation date) co the la date trong tuong lai (chua retire), khong skip
    # Hoac asset retired TRONG ky bao cao (vd dec/jan-mar) van can show transaction
    # ABAP LDB ADA khong filter DEAKT - de aggregator (proof list mode) tu loc theo BUDAT
    filtered = []
    skipped_deleted = 0
    for r in rows:
        # Skip deletion flag = 'X' (asset marked for deletion - chinh thuc loai)
        if (r.get('XLOEV', '') or '').strip() == 'X':
            skipped_deleted += 1
            continue
        filtered.append(r)
    
    log.info(
        f"ANLAV-equivalent ready: {len(filtered)} assets "
        f"({skipped_deleted} skipped XLOEV='X', {len(rows)} total)"
    )
    return filtered


def get_anlv_data_zfv015(
    sap: SAPClient,
    bukrs: str,
) -> dict[tuple, str]:
    """
    Load ANLV (insurance) - return map (BUKRS, ANLN1, ANLN2) -> VSART.
    
    Khac voi get_anlv_data() trong Section 10 (return dict tuple -> full record),
    ham nay return dict tuple -> VSART string truc tiep cho ZFV015.
    """
    builder = WhereConditionBuilder()
    where = builder.eq('BUKRS', [bukrs])
    
    try:
        rows = sap.read_table('ANLV', ANLV_FIELDS_ZFV015, where=where)
    except Exception as e:
        log.warning(
            f"ANLV not available in this system: {str(e)[:120]}. "
            f"VSART (insurance type) se de empty."
        )
        return {}
    
    result: dict[tuple, str] = {}
    for r in rows:
        key = (
            r.get('BUKRS', '').strip(),
            r.get('ANLN1', '').strip(),
            r.get('ANLN2', '').strip(),
        )
        result[key] = (r.get('VSART', '') or '').strip()
    log.info(f"ANLV (ZFV015) loaded: {len(rows)} insurance records")
    return result


def get_anlb_data_zfv015(
    sap: SAPClient,
    bukrs: str,
    afabe_list: list[str] = None,
) -> dict[tuple, dict]:
    """
    Load ANLB - Depreciation terms (cho ZFV015).
    
    Khac voi get_anlb_data() trong Section 10:
    - Section 10: yeu cau afabe_list (mandatory), filter latest BDATU
    - Section 14: afabe_list optional, lay first record per (BUKRS, ANLN1, ANLN2, AFABE)
    
    Returns: map (BUKRS, ANLN1, ANLN2, AFABE) -> {AFASL, NDJAR, NDPER, SCHRW, APROP}.
    """
    builder = WhereConditionBuilder()
    
    conditions = [builder.eq('BUKRS', [bukrs])]
    if afabe_list:
        conditions.append(builder.eq('AFABE', afabe_list))
    where = builder.merge(conditions)
    
    rows = sap.read_table('ANLB', ANLB_FIELDS_ZFV015, where=where)
    result: dict[tuple, dict] = {}
    for r in rows:
        key = (
            r.get('BUKRS', '').strip(),
            r.get('ANLN1', '').strip(),
            r.get('ANLN2', '').strip(),
            (r.get('AFABE', '') or '').strip(),
        )
        # First occurrence wins (ABAP: WKG-ANLB01/02 flag check)
        if key not in result:
            result[key] = {
                'AFASL': (r.get('AFASL', '') or '').strip(),
                'NDJAR': r.get('NDJAR', '0'),
                'NDPER': r.get('NDPER', '0'),
                'SCHRW': r.get('SCHRW', '0'),
                'APROP': r.get('APROP', '0'),
            }
    log.info(f"ANLB (ZFV015) loaded: {len(rows)} dep. records, {len(result)} unique keys")
    return result


def get_anek_data(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    monat: str = None,
) -> list[dict]:
    """
    Load ANEK - Document Header Asset Posting (cho proof list mode).
    
    Args:
        gjahr: Fiscal Year (string)
        monat: Fiscal Period (optional - filter by exact period if provided)
    """
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [gjahr]),
    ]
    if monat:
        conditions.append(builder.eq('MONAT', [monat]))
    where = builder.merge(conditions)
    
    # Step 1: Load CORE fields (chac chan ton tai)
    rows = sap.read_table('ANEK', ANEK_FIELDS_CORE, where=where)
    log.info(
        f"ANEK core loaded: {len(rows)} doc headers "
        f"(BUKRS={bukrs}, GJAHR={gjahr}, MONAT={monat})"
    )
    
    if not rows:
        return rows
    
    # Set default empty for optional fields
    row_index = {}
    for r in rows:
        key = (
            (r.get('BUKRS', '') or '').strip(),
            (r.get('ANLN1', '') or '').strip(),
            (r.get('ANLN2', '') or '').strip(),
            (r.get('GJAHR', '') or '').strip(),
            (r.get('LNRAN', '') or '').strip(),
        )
        row_index[key] = r
        for f in ANEK_FIELDS_OPTIONAL:
            r.setdefault(f, '')
    
    # Step 2: Probe optional fields (AWREF, AWORG) - co the khong ton tai
    # Thu batch truoc, fallback per-field neu fail
    try:
        opt_fields_with_key = ['BUKRS', 'ANLN1', 'ANLN2', 'GJAHR', 'LNRAN'] + ANEK_FIELDS_OPTIONAL
        opt_rows = sap.read_table('ANEK', opt_fields_with_key, where=where)
        for opt_r in opt_rows:
            key = (
                (opt_r.get('BUKRS', '') or '').strip(),
                (opt_r.get('ANLN1', '') or '').strip(),
                (opt_r.get('ANLN2', '') or '').strip(),
                (opt_r.get('GJAHR', '') or '').strip(),
                (opt_r.get('LNRAN', '') or '').strip(),
            )
            if key in row_index:
                target = row_index[key]
                for fld in ANEK_FIELDS_OPTIONAL:
                    val = opt_r.get(fld, '')
                    if val:
                        target[fld] = val
        log.info(f"ANEK optional fields (AWREF, AWORG) loaded together (batch)")
    except Exception as e:
        log.warning(f"ANEK optional batch failed: {str(e)[:100]} - probing one-by-one")
        for opt_field in ANEK_FIELDS_OPTIONAL:
            try:
                opt_rows = sap.read_table(
                    'ANEK',
                    ['BUKRS', 'ANLN1', 'ANLN2', 'GJAHR', 'LNRAN', opt_field],
                    where=where,
                )
                for opt_r in opt_rows:
                    key = (
                        (opt_r.get('BUKRS', '') or '').strip(),
                        (opt_r.get('ANLN1', '') or '').strip(),
                        (opt_r.get('ANLN2', '') or '').strip(),
                        (opt_r.get('GJAHR', '') or '').strip(),
                        (opt_r.get('LNRAN', '') or '').strip(),
                    )
                    if key in row_index and opt_r.get(opt_field, ''):
                        row_index[key][opt_field] = opt_r[opt_field]
                log.info(f"  ANEK field {opt_field} loaded")
            except Exception:
                log.warning(f"  ANEK field NOT available: {opt_field}")
    
    return rows


def get_anepv_data(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    afabe_list: list[str] = None,
) -> list[dict]:
    """
    Load ANEPV-equivalent data tu ANEP + ANEA tables (proof list mode).
    
    ANEPV la VIEW trong nhieu SAP system, khong RFC-readable (TABLE_NOT_AVAILABLE).
    Solution: query ANEP (transaction items) + ANEA (depreciation), join trong Python.
    
    Returns: list of dict voi keys = ANEPV_FIELDS (ANEP fields + NAFAV tu ANEA).
    """
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [gjahr]),
    ]
    if afabe_list:
        conditions.append(builder.eq('AFABE', afabe_list))
    where = builder.merge(conditions)
    
    # Step 1: Load ANEP (transaction items)
    anep_rows = sap.read_table('ANEP', ANEP_FIELDS, where=where)
    log.info(
        f"ANEP loaded: {len(anep_rows)} line items "
        f"(BUKRS={bukrs}, GJAHR={gjahr})"
    )
    
    if not anep_rows:
        return []
    
    # Step 2: Load ANEA (depreciation amounts) - cung WHERE
    try:
        anea_rows = sap.read_table('ANEA', ANEA_FIELDS, where=where)
        log.info(f"ANEA loaded: {len(anea_rows)} dep. records")
    except Exception as e:
        log.warning(
            f"ANEA load failed: {str(e)[:120]}. NAFAV (book value adjustment) "
            f"se = 0 cho moi transactions."
        )
        anea_rows = []
    
    # Step 3: Index ANEA by (BUKRS, ANLN1, ANLN2, GJAHR, LNRAN, AFABE)
    anea_map: dict[tuple, str] = {}
    for r in anea_rows:
        key = (
            (r.get('BUKRS', '') or '').strip(),
            (r.get('ANLN1', '') or '').strip(),
            (r.get('ANLN2', '') or '').strip(),
            (r.get('GJAHR', '') or '').strip(),
            (r.get('LNRAN', '') or '').strip(),
            (r.get('AFABE', '') or '').strip(),
        )
        anea_map[key] = r.get('NAFAV', '0') or '0'
    
    # Step 4: Merge - augment ANEP rows with NAFAV from ANEA
    result = []
    matched = 0
    for r in anep_rows:
        key = (
            (r.get('BUKRS', '') or '').strip(),
            (r.get('ANLN1', '') or '').strip(),
            (r.get('ANLN2', '') or '').strip(),
            (r.get('GJAHR', '') or '').strip(),
            (r.get('LNRAN', '') or '').strip(),
            (r.get('AFABE', '') or '').strip(),
        )
        nafav = anea_map.get(key, '0')
        if nafav and nafav != '0':
            matched += 1
        r['NAFAV'] = nafav
        result.append(r)
    
    log.info(f"ANEP+ANEA merged: {matched}/{len(result)} rows have NAFAV")
    return result


def get_t093b_data_zfv015(
    sap: SAPClient,
    bukrs: str,
) -> dict[str, str]:
    """
    Load T093B - Company code dep area currency (cho ZFV015).
    
    Khac voi get_t093b_currency() trong Section 10 (yeu cau afabe_list cu the),
    ham nay lay TAT CA areas cua 1 BUKRS.
    
    Returns: map AFABE -> WAERS.
    """
    builder = WhereConditionBuilder()
    where = builder.eq('BUKRS', [bukrs])
    
    # Re-use T093B_FIELDS (da co o Section 10: ['BUKRS', 'AFABE', 'WAERS'])
    rows = sap.read_table('T093B', T093B_FIELDS, where=where)
    result: dict[str, str] = {}
    for r in rows:
        afabe = (r.get('AFABE', '') or '').strip()
        waers = (r.get('WAERS', '') or '').strip()
        if afabe:
            result[afabe] = waers
    log.info(f"T093B (ZFV015) loaded: {len(result)} dep. areas (BUKRS={bukrs})")
    return result


def get_tabwt_data(
    sap: SAPClient,
    spras: str = 'E',
) -> dict[str, str]:
    """
    Load TABWT - Asset transaction type texts.
    
    Returns: map BWASL -> BWATXT.
    """
    builder = WhereConditionBuilder()
    where = builder.eq('SPRAS', [spras])
    
    rows = sap.read_table('TABWT', TABWT_FIELDS, where=where)
    result: dict[str, str] = {}
    for r in rows:
        bwasl = (r.get('BWASL', '') or '').strip()
        bwatxt = (r.get('BWATXT', '') or '').strip()
        if bwasl:
            result[bwasl] = bwatxt
    log.info(f"TABWT loaded: {len(result)} transaction type texts")
    return result


def get_lfa1_with_names(
    sap: SAPClient,
    lifnr_list: list[str],
    valid_date: str = None,  # kept for backwards-compat but ignored
) -> dict[str, str]:
    """
    Load vendor (LFA1) + address names (ADRC).
    
    Re-uses existing get_lfa1_adrnr() + get_adrc_name1() from Section 10.
    
    Args:
        lifnr_list: List of vendor numbers
        valid_date: kept for API compat (Section 10 get_adrc_name1 doesn't filter by date)
    
    Returns: map LIFNR -> NAME1.
    """
    if not lifnr_list:
        return {}
    
    # Use existing Section 10 function (returns dict LIFNR -> ADRNR)
    lfa1_adrnr = get_lfa1_adrnr(sap, lifnr_list)
    if not lfa1_adrnr:
        return {}
    
    # Get NAME1 cho cac ADRNR (use existing Section 10 function)
    adrnr_set = sorted({a for a in lfa1_adrnr.values() if a})
    adrc_name1 = get_adrc_name1(sap, adrnr_set) if adrnr_set else {}
    
    # Build LIFNR -> NAME1 map
    result: dict[str, str] = {}
    for lifnr, adrnr in lfa1_adrnr.items():
        if adrnr and adrnr in adrc_name1:
            result[lifnr] = adrc_name1[adrnr]
    
    log.info(f"LFA1+ADRC vendor names: {len(result)} entries")
    return result


def get_bkpf_reverse_docs(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    belnr_list: list[str],
) -> dict[str, str]:
    """
    Load BKPF - Reverse Document Numbers (STBLG).
    
    Returns: map BELNR -> STBLG (chi mappings co STBLG khong rong).
    """
    if not belnr_list:
        return {}
    unique_belnr = sorted(set(b for b in belnr_list if b))
    if not unique_belnr:
        return {}
    
    builder = WhereConditionBuilder()
    
    BATCH = 30
    all_rows = []
    for i in range(0, len(unique_belnr), BATCH):
        batch = unique_belnr[i:i + BATCH]
        conditions = [
            builder.eq('BUKRS', [bukrs]),
            builder.eq('GJAHR', [gjahr]),
            builder.eq('BELNR', batch),
        ]
        where = builder.merge(conditions)
        chunk = sap.read_table('BKPF', BKPF_ASSET_FIELDS, where=where)
        all_rows.extend(chunk)
    
    result: dict[str, str] = {}
    for r in all_rows:
        belnr = (r.get('BELNR', '') or '').strip()
        stblg = (r.get('STBLG', '') or '').strip()
        if belnr and stblg:
            result[belnr] = stblg
    log.info(f"BKPF reverse docs: {len(result)} mappings")
    return result


def get_bseg_asset_fi_docs(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    anln1_list: list[str],
) -> dict[tuple, str]:
    """
    Map asset transactions -> FI doc number qua BSEG.
    
    Trong V010 S/4HANA system:
      - ANEK.BELNR va ANEP.BELNR la INTERNAL asset doc (vd '0000000030')
      - FI doc that su nam trong BSEG/BKPF (vd '4000000046')
      - BSEG co cot ANLN1/ANLN2 link truc tiep den asset
      - BSEG.BELNR la FI doc number can dung cho cot DocumentNo
    
    Args:
        anln1_list: list of ANLN1 (Main Asset Number) values
    
    Returns:
        dict {(anln1, anln2, anbwa): fi_belnr}
        Caller co the lookup theo (anln1, anln2, bwasl).
        Neu khong tim duoc (anln1, anln2, anbwa), thu (anln1, anln2) fallback.
    """
    if not anln1_list:
        return {}
    unique_anln1 = sorted(set(a for a in anln1_list if a))
    if not unique_anln1:
        return {}
    
    # BSEG fields - try with ANBWA (asset transaction type) for precise match
    BSEG_FIELDS_PRIMARY = [
        'BUKRS', 'BELNR', 'GJAHR', 'BUZEI',
        'ANLN1', 'ANLN2',
        'ANBWA',          # Asset transaction type (= ANEP.BWASL)
        'DMBTR',          # Amount in local currency
    ]
    # Fallback fields if ANBWA not available
    BSEG_FIELDS_FALLBACK = [
        'BUKRS', 'BELNR', 'GJAHR', 'BUZEI',
        'ANLN1', 'ANLN2',
        'DMBTR',
    ]
    
    builder = WhereConditionBuilder()
    
    # BSEG la table khong lo - moi batch ANLN1 query ton ~120s du tra ve it row.
    # Batch lon hon giam so round-trip. SAP read_table handle duoc 100+ ANLN1 trong 1 IN clause.
    BATCH = 100
    all_rows = []
    fields_used = BSEG_FIELDS_PRIMARY
    
    import time
    t_start = time.time()
    
    for i in range(0, len(unique_anln1), BATCH):
        batch = unique_anln1[i:i + BATCH]
        conditions = [
            builder.eq('BUKRS', [bukrs]),
            builder.eq('GJAHR', [gjahr]),
            builder.eq('ANLN1', batch),
        ]
        where = builder.merge(conditions)
        
        try:
            chunk = sap.read_table('BSEG', fields_used, where=where)
            all_rows.extend(chunk)
        except Exception as e:
            err_msg = str(e)[:120]
            log.warning(f"BSEG asset query batch failed with primary fields: {err_msg}")
            # Fallback: drop ANBWA
            if fields_used == BSEG_FIELDS_PRIMARY:
                fields_used = BSEG_FIELDS_FALLBACK
                try:
                    chunk = sap.read_table('BSEG', fields_used, where=where)
                    all_rows.extend(chunk)
                    log.info("BSEG asset query: using fallback fields (no ANBWA)")
                except Exception as e2:
                    log.warning(f"BSEG fallback also failed: {str(e2)[:120]}")
                    return {}
            else:
                return {}
    
    # Build mapping with multi-level keys
    mapping: dict[tuple, str] = {}
    
    for r in all_rows:
        anln1 = (r.get('ANLN1', '') or '').strip()
        anln2 = (r.get('ANLN2', '') or '').strip()
        anbwa = (r.get('ANBWA', '') or '').strip()
        belnr = (r.get('BELNR', '') or '').strip()
        
        if not (anln1 and belnr):
            continue
        # Most specific: (anln1, anln2, anbwa)
        if anbwa:
            key_specific = (anln1, anln2, anbwa)
            mapping.setdefault(key_specific, belnr)
        # Fallback: (anln1, anln2) - lay record dau tien
        key_general = (anln1, anln2)
        mapping.setdefault(key_general, belnr)
    
    log.info(
        f"BSEG asset->FI doc mapping: {len(mapping)} entries "
        f"from {len(all_rows)} BSEG rows (queried {len(unique_anln1)} assets, "
        f"elapsed={time.time()-t_start:.1f}s)"
    )
    return mapping


def get_bkpf_asset_fi_docs(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    asset_doc_list: list[str],
) -> dict[str, str]:
    """
    DEPRECATED: AWREF khong ton tai trong BKPF cua V010 S/4HANA.
    Dung get_bseg_asset_fi_docs() thay the.
    
    Giu ham nay de backwards-compatible voi code import cu.
    """
    log.warning(
        "get_bkpf_asset_fi_docs is deprecated (AWREF not in V010 BKPF). "
        "Use get_bseg_asset_fi_docs instead."
    )
    return {}

