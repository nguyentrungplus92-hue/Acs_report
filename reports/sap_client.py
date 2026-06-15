"""
=============================================================================
  SAP RFC CLIENT - Kết nối SAP qua pyrfc + RFC_READ_TABLE
=============================================================================

File này port từ 3 files SAP cũ của team, thích ứng cho ACS Reports (FI module).

CẤU TRÚC (refactored 2026/06 - clean version):
  PART A: CORE INFRASTRUCTURE      - Config, WHERE builder, SAPClient
  PART B: SHARED UTILITIES         - _parse_decimal, _select_options_filter, ...
  PART C: SHARED QUERIES           - 1 function/table dùng bởi >=2 reports
                                     (query_t001, query_lfa1, query_anla, ...)
  PART D: SHARED SEMANTIC HELPERS  - Compose nhiều Part C calls có business logic
                                     (get_company_info, get_vendor_names, ...)
  PART E: PER-REPORT QUERIES       - Functions chỉ dùng cho 1 report
    E.1  ZFV0001 - Balance Sheet
    E.3  ZFV0003 - Expenses List
    E.4  ZFV0004 - Print Documents
    E.5  ZFV0005 - Bankroll Status
    E.6  ZFV0007 - Fixed Asset Depreciation
    E.7  ZFV0010 - Expense Detail (CCA)
    E.8  ZFV0011 - Expense Detail (PCA)
    E.9  ZFV0012 - Profit Center Increase/Decrease
    E.10 ZFV0015 - Asset Proof List

USAGE PATTERN (cho code mới):
  # Report file tự khai báo fields cần ở đầu, không hard-code trong sap_client
  from reports.sap_client import query_lfa1, get_vendor_names

  LFA1_FIELDS_NEEDED = ['LIFNR', 'ADRNR']  # tùy report quyết định
  rows = query_lfa1(sap, lifnr_list, fields=LFA1_FIELDS_NEEDED)

  # Hoặc dùng default fields của query function:
  rows = query_lfa1(sap, lifnr_list)  # sẽ dùng LFA1_FIELDS_DEFAULT

CONVENTIONS:
  - query_xxx()  → Part C/E: pure data access, caller chọn fields
  - get_xxx()    → Part D: semantic helpers, return cleaned/joined data
  - _xxx()       → Part B: internal helpers, không export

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
# =============================================================================
# PART A: CORE INFRASTRUCTURE
# =============================================================================
# =============================================================================

# -----------------------------------------------------------------------------
# A.1 - CONFIG
# -----------------------------------------------------------------------------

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


# -----------------------------------------------------------------------------
# A.2 - WHERE CONDITION BUILDER
# -----------------------------------------------------------------------------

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


# -----------------------------------------------------------------------------
# A.3 - SAP CLIENT
# -----------------------------------------------------------------------------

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
# =============================================================================
# PART B: SHARED UTILITIES
# =============================================================================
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
      (SAP fill '*' khi value vuot qua field width)
    """
    if not value or value.strip() == '':
        return Decimal('0')
    
    v = value.strip()
    
    # Handle trailing minus first
    negative = v.endswith('-')
    if negative:
        v = v[:-1].strip()
    
    # Handle SAP overflow indicator: '*'
    if '*' in v:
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
    
    Logic SAP SELECT-OPTIONS (giong WHERE field IN so_field):
        - low='', high=''       → no filter, pass all
        - low='X', high=''      → exact match: value == 'X'
        - low='', high='Y'      → exact match: value == 'Y'
        - low='X', high='X'     → exact match: value == 'X'
        - low='X', high='Y'     → range: X <= value <= Y
    """
    low = (low or '').strip()
    high = (high or '').strip()
    value = (value or '').strip()
    
    if not low and not high:
        return True
    if low and not high:
        return value == low
    if high and not low:
        return value == high
    if low == high:
        return value == low
    
    return low <= value <= high


def _select_options_to_where(builder, field: str, options: list[tuple]) -> list[dict]:
    """
    Helper: convert SELECT-OPTIONS list (sign, opt, low, high) thanh WHERE.
    
    Args:
        builder: WhereConditionBuilder
        field: field name
        options: list of (sign, opt, low, high) tuples
                 sign='I' (include), opt='EQ','BT','GE','LE'
    """
    if not options:
        return []
    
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


def _filter_latest_by_bdatu(
    rows: list[dict],
    key_fields: list[str],
    bdatu_field: str = 'BDATU',
) -> dict[tuple, dict]:
    """
    Generic helper: filter latest record per key by max BDATU.
    
    Args:
        rows: list of dict
        key_fields: list of field names tao key (vd ['BUKRS', 'ANLN1', 'ANLN2'])
        bdatu_field: field name to compare for "latest"
    
    Returns:
        dict {key_tuple: record}
    """
    result: dict[tuple, dict] = {}
    for r in rows:
        key = tuple((r.get(f, '') or '').strip() for f in key_fields)
        if not key[0]:  # primary key empty
            continue
        bdatu = r.get(bdatu_field, '')
        existing = result.get(key)
        if existing is None or bdatu > existing.get(bdatu_field, ''):
            result[key] = r
    return result


def _batch_query(
    sap: SAPClient,
    table: str,
    fields: list[str],
    field_name: str,
    values: list[str],
    extra_conditions: list[list[dict]] = None,
    batch_size: int = 30,
) -> list[dict]:
    """
    Generic batched IN query - tranh OPTIONS overflow 512 chars.
    
    Args:
        table: SAP table name
        fields: fields to read
        field_name: field name cua IN clause (vd 'BELNR')
        values: list of values to filter (sẽ dedupe + sort)
        extra_conditions: optional additional WHERE conditions
        batch_size: số values per batch (default 30)
    """
    if not values:
        return []
    
    unique = sorted(set(v for v in values if v))
    if not unique:
        return []
    
    builder = WhereConditionBuilder()
    all_rows = []
    
    for i in range(0, len(unique), batch_size):
        batch = unique[i:i + batch_size]
        conditions = list(extra_conditions or [])
        conditions.append(builder.eq(field_name, batch))
        where = builder.merge(conditions)
        chunk = sap.read_table(table, fields, where=where)
        all_rows.extend(chunk)
    
    if len(unique) > batch_size:
        log.info(
            f"{table} batched: {len(unique)} {field_name} values in "
            f"{(len(unique) + batch_size - 1) // batch_size} batches, "
            f"got {len(all_rows)} rows"
        )
    
    return all_rows


# =============================================================================
# =============================================================================
# PART C: SHARED QUERIES (dùng bởi >= 2 reports)
# =============================================================================
# =============================================================================
# Mỗi function là 1 query thuần cho 1 table.
# Caller truyền `fields` để chỉ lấy đúng những trường cần.
# Comment "Dùng bởi: ZFV..." cho biết reports nào dùng.
# =============================================================================


# -----------------------------------------------------------------------------
# C.1 - GENERAL MASTER (T001, ADRC, T247)
# Dùng bởi: TẤT CẢ reports
# -----------------------------------------------------------------------------

T001_FIELDS_DEFAULT = ['BUKRS', 'BUTXT', 'WAERS', 'ADRNR']
ADRC_FIELDS_DEFAULT = ['ADDRNUMBER', 'DATE_FROM', 'NATION', 'NAME1', 'NAME2']
T247_FIELDS_DEFAULT = ['SPRAS', 'MNR', 'LTX']


def query_t001(
    sap: SAPClient,
    bukrs_list: list[str] = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic T001 (Company Codes) query.
    
    Dùng bởi: TẤT CẢ reports (ZFV0001..ZFV0015) qua get_company_info().
    
    Args:
        bukrs_list: Filter company codes (None = all)
        fields: Default ['BUKRS', 'BUTXT', 'WAERS', 'ADRNR']
    """
    fields = fields or T001_FIELDS_DEFAULT
    
    if not bukrs_list:
        return sap.read_table('T001', fields)
    
    builder = WhereConditionBuilder()
    where = builder.eq('BUKRS', bukrs_list)
    return sap.read_table('T001', fields, where=where)


def query_adrc(
    sap: SAPClient,
    addrnumber_list: list[str] = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic ADRC (Addresses) query.
    
    Dùng bởi: TẤT CẢ reports (qua get_company_info, get_vendor_names, etc.)
    
    Args:
        addrnumber_list: Filter address numbers (None = all)
        fields: Default ['ADDRNUMBER', 'DATE_FROM', 'NATION', 'NAME1', 'NAME2']
    """
    fields = fields or ADRC_FIELDS_DEFAULT
    
    if not addrnumber_list:
        return sap.read_table('ADRC', fields)
    
    return _batch_query(
        sap, 'ADRC', fields,
        field_name='ADDRNUMBER',
        values=addrnumber_list,
        batch_size=100,
    )


def query_t247(
    sap: SAPClient,
    spras: str = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic T247 (Month Names) query.
    
    Dùng bởi: ZFV0001, ZFV0002, ZFV0003 (qua GET_MONTH_AND_YEAR).
    
    Args:
        spras: Filter by language (None = all)
        fields: Default ['SPRAS', 'MNR', 'LTX']
    """
    fields = fields or T247_FIELDS_DEFAULT
    
    if not spras:
        return sap.read_table('T247', fields)
    
    builder = WhereConditionBuilder()
    where = builder.eq('SPRAS', [spras])
    return sap.read_table('T247', fields, where=where)


# -----------------------------------------------------------------------------
# C.2 - CUSTOMER/VENDOR (LFA1)
# Dùng bởi: ZFV0004, ZFV0007, ZFV0015
# -----------------------------------------------------------------------------

LFA1_FIELDS_DEFAULT = ['LIFNR', 'ADRNR']


def query_lfa1(
    sap: SAPClient,
    lifnr_list: list[str] = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic LFA1 (Vendor Master) query.
    
    Dùng bởi:
        - ZFV0004 (Print Documents): get vendor ADRNR
        - ZFV0007 (Fixed Asset Dep): get vendor ADRNR for names
        - ZFV0015 (Asset Proof List): qua get_vendor_names()
    
    Args:
        lifnr_list: Filter vendors (None = all)
        fields: Default ['LIFNR', 'ADRNR']
    """
    fields = fields or LFA1_FIELDS_DEFAULT
    
    if not lifnr_list:
        return sap.read_table('LFA1', fields)
    
    return _batch_query(
        sap, 'LFA1', fields,
        field_name='LIFNR',
        values=lifnr_list,
        batch_size=100,
    )


# -----------------------------------------------------------------------------
# C.3 - G/L ACCOUNT MASTER (SKAT)
# Dùng bởi: ZFV0003, ZFV0004, ZFV0005, ZFV0010, ZFV0011
# -----------------------------------------------------------------------------

SKAT_FIELDS_DEFAULT = ['SPRAS', 'KTOPL', 'SAKNR', 'TXT50']


def query_skat(
    sap: SAPClient,
    ktopl: str,
    saknr_list: list[str] = None,
    spras: str = 'E',
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic SKAT (G/L Account Description) query.
    
    Dùng bởi:
        - ZFV0003 (Expenses): get TXT50 cho accounts
        - ZFV0004 (Print Doc): get TXT50 cho accounts
        - ZFV0005 (Bankroll): get TXT50 cho accounts
        - ZFV0010 (CCA): get TXT50 cho KSTAR
        - ZFV0011 (PCA): get TXT50 cho accounts
    
    Args:
        ktopl: Chart of Accounts (vd 'V001')
        saknr_list: Filter accounts (None = all in CoA)
        spras: Language (default 'E')
        fields: Default ['SPRAS', 'KTOPL', 'SAKNR', 'TXT50']
    """
    fields = fields or SKAT_FIELDS_DEFAULT
    if not ktopl:
        return []
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('SPRAS', [spras]),
        builder.eq('KTOPL', [ktopl]),
    ]
    
    if not saknr_list:
        where = builder.merge(base_conditions)
        return sap.read_table('SKAT', fields, where=where)
    
    return _batch_query(
        sap, 'SKAT', fields,
        field_name='SAKNR',
        values=saknr_list,
        extra_conditions=base_conditions,
        batch_size=30,
    )


# -----------------------------------------------------------------------------
# C.4 - FS VERSION (T011, FAGL_011PC/ZC/QT)
# Dùng bởi: ZFV0001, ZFV0002, ZFV0003, ZFV0010, ZFV0011, ZFV0012
# -----------------------------------------------------------------------------

T011_FIELDS_DEFAULT = ['VERSN', 'KTOPL', 'ERGAK']

FAGL_011PC_FIELDS_DEFAULT = [
    'VERSN', 'ID', 'TYPE', 'ERGSL', 'PARENT', 'CHILD', 'NEXTN',
    'STUFE', 'SUMME', 'SIGN',
]

FAGL_011ZC_FIELDS_DEFAULT = [
    'VERSN', 'ERGSL', 'KTOPL', 'VONKT', 'BISKT',
    'XSOLL', 'XHABN', 'XVERD',
]


def query_t011(
    sap: SAPClient,
    versn: str = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic T011 (FS Version Header) query.
    
    Dùng bởi: ZFV0001, ZFV0002, ZFV0003 (qua get_fs_version_info)
              ZFV0010, ZFV0011, ZFV0012 (cần KTOPL)
    
    Args:
        versn: Filter version (None = all)
        fields: Default ['VERSN', 'KTOPL', 'ERGAK']
    """
    fields = fields or T011_FIELDS_DEFAULT
    
    if not versn:
        return sap.read_table('T011', fields)
    
    builder = WhereConditionBuilder()
    where = builder.eq('VERSN', [versn])
    return sap.read_table('T011', fields, where=where)


def query_fagl_011pc(
    sap: SAPClient,
    versn: str,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic FAGL_011PC (FS Position Catalog) query.
    
    Dùng bởi: ZFV0001, ZFV0002, ZFV0003 (qua get_fs_version_tree)
    """
    fields = fields or FAGL_011PC_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    where = builder.eq('VERSN', [versn])
    return sap.read_table('FAGL_011PC', fields, where=where)


def query_fagl_011zc(
    sap: SAPClient,
    versn: str,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic FAGL_011ZC (FS Account Intervals) query.
    
    Dùng bởi: ZFV0001, ZFV0002, ZFV0003 (qua get_fs_version_tree)
    """
    fields = fields or FAGL_011ZC_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    where = builder.eq('VERSN', [versn])
    return sap.read_table('FAGL_011ZC', fields, where=where)


def query_fagl_011qt(
    sap: SAPClient,
    versn: str,
    spras: str = 'E',
    text_field: str = 'TXT45',
) -> list[dict]:
    """
    Generic FAGL_011QT (FS Position Texts) query.
    
    Dùng bởi: ZFV0001, ZFV0002, ZFV0003 (qua get_fs_version_tree)
    
    Note: Text field name varies by system.
    Default 'TXT45', alternatives: 'ERGSLT', 'TXT50' - caller có thể override.
    """
    fields = ['VERSN', 'ERGSL', 'SPRAS', text_field]
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('VERSN', [versn]),
        builder.eq('SPRAS', [spras]),
    ]
    where = builder.merge(conditions)
    return sap.read_table('FAGL_011QT', fields, where=where)


# -----------------------------------------------------------------------------
# C.5 - TOTALS TABLES (GLT0, GLPCT)
# Dùng bởi: ZFV0001+ZFV0003 (GLT0), ZFV0002+ZFV0011+ZFV0012 (GLPCT)
# -----------------------------------------------------------------------------

GLT0_KEY_FIELDS_DEFAULT = [
    'RLDNR', 'RRCTY', 'RVERS', 'BUKRS', 'RYEAR',
    'RACCT', 'RBUSA', 'RTCUR', 'DRCRK', 'RPMAX',
]
GLT0_AMOUNT_FIELDS_DEFAULT = [
    'HSLVT',
    'HSL01', 'HSL02', 'HSL03', 'HSL04', 'HSL05', 'HSL06',
    'HSL07', 'HSL08', 'HSL09', 'HSL10', 'HSL11', 'HSL12',
    'HSL13', 'HSL14', 'HSL15', 'HSL16',
    'TSLVT',
    'TSL01', 'TSL02', 'TSL03', 'TSL04', 'TSL05', 'TSL06',
    'TSL07', 'TSL08', 'TSL09', 'TSL10', 'TSL11', 'TSL12',
    'TSL13', 'TSL14', 'TSL15', 'TSL16',
]
GLT0_FIELDS_DEFAULT = GLT0_KEY_FIELDS_DEFAULT + GLT0_AMOUNT_FIELDS_DEFAULT


def query_glt0(
    sap: SAPClient,
    bukrs: str,
    fiscal_year: int,
    rldnr: str = '00',
    rrcty: str = '0',
    rvers: str = '001',
    rpmax: str = '016',
    business_areas: list[str] = None,
    currency: str = '',
    fields: list[str] = None,
    parse_amounts: bool = True,
) -> list[dict]:
    """
    Generic GLT0 (G/L Transaction Figures) query.
    
    Dùng bởi:
        - ZFV0001 (Balance Sheet): full HSL fields, LC only
        - ZFV0003 (Expenses List): full HSL fields
        - ZFV0005 (Bankroll): có thể dùng cho TSL fields
    
    Args:
        bukrs: Company Code
        fiscal_year: Year
        rldnr/rrcty/rvers/rpmax: Filter keys
        business_areas: Optional filter
        currency: Filter RTCUR (empty = all)
        fields: Override default fields
        parse_amounts: Tự động parse HSL/TSL fields về Decimal (default True)
    """
    fields = fields or GLT0_FIELDS_DEFAULT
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
    raw_rows = sap.read_table('GLT0', fields, where=where)
    
    if parse_amounts:
        for row in raw_rows:
            for field in fields:
                if field.startswith(('HSL', 'TSL')):
                    row[field] = _parse_decimal(row.get(field, ''))
    
    return raw_rows


def query_glpct(
    sap: SAPClient,
    fields: list[str],
    rldnr: str = '8A',
    rrcty: str = '0',
    rvers: str = '000',
    ryear: str = None,
    bukrs: str = None,
    kokrs: str = None,
    prctr_list: list[str] = None,
    rpmax: str = None,
    stagr: str = None,
    extra_filters: list[tuple[str, str]] = None,
) -> list[dict]:
    """
    Generic GLPCT (EC-PCA Totals) query.
    
    Dùng bởi:
        - ZFV0002 (P&L): MSL fields với RACCT=SPACE filter
        - ZFV0011 (PCA Expense Detail): HSL fields với RHOART filter
        - ZFV0012 (PC Inc/Dec): HSL + MSL fields
    
    Args:
        fields: Caller phai khai bao fields can lay (vd ['RPRCTR', 'RACCT', 'HSL01', 'HSL02'])
        rldnr/rrcty/rvers: Ledger keys (default 8A/0/000)
        ryear: Filter fiscal year
        bukrs: Filter RBUKRS
        kokrs: Filter KOKRS
        prctr_list: Filter RPRCTR list (sẽ batch nếu >30)
        rpmax: Filter RPMAX
        stagr: Filter STAGR
        extra_filters: List of (field, value) tuples for additional eq filters
    
    Returns:
        Raw rows. Caller tự parse HSL/MSL fields nếu cần.
    """
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('RLDNR', [rldnr]),
        builder.eq('RRCTY', [rrcty]),
        builder.eq('RVERS', [rvers]),
    ]
    if ryear:
        conditions.append(builder.eq('RYEAR', [ryear]))
    if bukrs:
        conditions.append(builder.eq('RBUKRS', [bukrs]))
    if kokrs:
        conditions.append(builder.eq('KOKRS', [kokrs]))
    if rpmax:
        conditions.append(builder.eq('RPMAX', [rpmax]))
    if stagr:
        conditions.append(builder.eq('STAGR', [stagr]))
    
    if extra_filters:
        for fld, val in extra_filters:
            conditions.append(builder.eq(fld, [val]))
    
    # Profit center batching
    if prctr_list:
        if len(prctr_list) <= 30:
            conditions.append(builder.eq('RPRCTR', prctr_list))
            where = builder.merge(conditions)
            return sap.read_table('GLPCT', fields, where=where)
        else:
            return _batch_query(
                sap, 'GLPCT', fields,
                field_name='RPRCTR',
                values=prctr_list,
                extra_conditions=conditions,
                batch_size=30,
            )
    
    where = builder.merge(conditions)
    return sap.read_table('GLPCT', fields, where=where)


# -----------------------------------------------------------------------------
# C.6 - PROFIT CENTER MASTER (CEPC)
# Dùng bởi: ZFV0002, ZFV0012
# -----------------------------------------------------------------------------

CEPC_FIELDS_DEFAULT = ['PRCTR', 'DATBI', 'KOKRS']


def query_cepc(
    sap: SAPClient,
    kokrs: str = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic CEPC (Profit Center Master) query.
    
    Dùng bởi:
        - ZFV0002 (P&L): basic fields PRCTR/DATBI/KOKRS
        - ZFV0012 (PC Inc/Dec): cần thêm DATAB cho validity check
    
    Args:
        kokrs: Filter Controlling Area
        fields: Default ['PRCTR', 'DATBI', 'KOKRS']. 
                ZFV0012 truyền thêm 'DATAB'.
    """
    fields = fields or CEPC_FIELDS_DEFAULT
    
    builder = WhereConditionBuilder()
    where = builder.eq('KOKRS', [kokrs]) if kokrs else []
    
    return sap.read_table('CEPC', fields, where=where)


# -----------------------------------------------------------------------------
# C.7 - ASSET MASTER SHARED (ANLA, ANLZ, ANLV, ANLB, T093B)
# Dùng bởi: ZFV0004, ZFV0007, ZFV0015
# -----------------------------------------------------------------------------

# ANLA CORE fields - chac chan ton tai trong moi system
ANLA_FIELDS_CORE = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'ANLKL', 'AKTIV', 'TXT50',
]

# ANLA OPTIONAL fields - co the khong ton tai trong S/4HANA
# (V010 system khong co: STORT, RAUMN, KOSTL, XSTIL, ADATU - moved to ANLZ)
ANLA_FIELDS_OPTIONAL_COMMON = [
    'TXA50', 'INVNR', 'MENGE', 'MEINS', 'LIFNR',
    'LIEFE', 'STORT', 'RAUMN', 'KOSTL',
    'ORD41', 'ORD42', 'ORD43', 'ORD44',
    'XSTIL', 'XAFABCH', 'ADATU',
    'DEAKT', 'XLOEV',
]


def query_anla(
    sap: SAPClient,
    fields: list[str],
    bukrs: str = None,
    anln1_list: list[str] = None,
    anlkl_list: list[str] = None,
    probe_optional: bool = False,
) -> list[dict]:
    """
    Generic ANLA (Asset Master) query.
    
    Dùng bởi:
        - ZFV0004 (Print Doc): chi can ['BUKRS','ANLN1','ANLN2','TXT50']
        - ZFV0007 (Fixed Asset Dep): nhieu fields ke ca optional
        - ZFV0015 (Asset Proof): nhieu fields ke ca leasing
    
    Args:
        fields: List fields can lay (caller tu khai bao)
        bukrs: Filter company code
        anln1_list: Filter asset numbers
        anlkl_list: Filter asset classes
        probe_optional: Neu True, thu probe tung field neu batch fail
                        (cho fields khong chac ton tai trong S/4HANA).
                        Returns rows voi missing fields = empty string.
    
    Note ve V010 system:
        - Fields STORT/RAUMN/KOSTL/XSTIL/ADATU KHONG co trong ANLA (move sang ANLZ)
        - Phai dung query_anlz() de lay nhung field do
    """
    builder = WhereConditionBuilder()
    conditions = []
    if bukrs:
        conditions.append(builder.eq('BUKRS', [bukrs]))
    if anlkl_list:
        conditions.append(builder.eq('ANLKL', anlkl_list))
    where = builder.merge(conditions)
    
    # ANLN1 filter (batched if needed)
    if anln1_list:
        if len(anln1_list) <= 100:
            anln1_cond = builder.eq('ANLN1', anln1_list)
            where = builder.merge([where, anln1_cond]) if where else anln1_cond
            rows = _try_read_anla(sap, fields, where, probe_optional)
        else:
            rows = []
            for i in range(0, len(anln1_list), 100):
                batch = anln1_list[i:i+100]
                anln1_cond = builder.eq('ANLN1', batch)
                w = builder.merge([where, anln1_cond]) if where else anln1_cond
                rows.extend(_try_read_anla(sap, fields, w, probe_optional))
    else:
        rows = _try_read_anla(sap, fields, where, probe_optional)
    
    log.info(f"ANLA loaded: {len(rows)} assets (fields={len(fields)}, probe={probe_optional})")
    return rows


def _try_read_anla(sap, fields, where, probe_optional):
    """Helper: try batch query, fallback probe one-by-one if needed."""
    try:
        return sap.read_table('ANLA', fields, where=where)
    except Exception as e:
        if not probe_optional:
            raise
        log.warning(f"ANLA batch failed: {str(e)[:100]} - probing one-by-one")
        return _probe_fields(sap, 'ANLA', ['BUKRS', 'ANLN1', 'ANLN2'], fields, where)


def _probe_fields(
    sap: SAPClient,
    table: str,
    key_fields: list[str],
    all_fields: list[str],
    where: list[dict],
) -> list[dict]:
    """
    Probe optional fields one-by-one. Skip fields that don't exist.
    
    Args:
        key_fields: Fields chac chan co (dung lam key merge)
        all_fields: Full list fields can probe
    """
    # Step 1: Load key fields first (must succeed)
    rows = sap.read_table(table, key_fields, where=where)
    if not rows:
        return rows
    
    # Index by key
    row_index = {}
    for r in rows:
        key = tuple((r.get(f, '') or '').strip() for f in key_fields)
        row_index[key] = r
        # Default empty for missing optional fields
        for f in all_fields:
            r.setdefault(f, '')
    
    # Step 2: Probe each optional field
    optional = [f for f in all_fields if f not in key_fields]
    
    # Try batch first
    try:
        batch_fields = key_fields + optional
        batch_rows = sap.read_table(table, batch_fields, where=where)
        for br in batch_rows:
            key = tuple((br.get(f, '') or '').strip() for f in key_fields)
            if key in row_index:
                for fld in optional:
                    val = br.get(fld, '')
                    if val:
                        row_index[key][fld] = val
        log.info(f"  {table} optional batch OK")
        return rows
    except Exception:
        pass
    
    # Fallback: probe one-by-one
    for opt_field in optional:
        try:
            opt_rows = sap.read_table(
                table, key_fields + [opt_field], where=where
            )
            for opt_r in opt_rows:
                key = tuple((opt_r.get(f, '') or '').strip() for f in key_fields)
                if key in row_index and opt_r.get(opt_field, ''):
                    row_index[key][opt_field] = opt_r[opt_field]
        except Exception:
            log.warning(f"  {table} field NOT available: {opt_field}")
    
    return rows


# ANLZ - Time-dependent allocation (S/4HANA: chua KOSTL/STORT/RAUMN)
ANLZ_FIELDS_DEFAULT = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'BDATU', 'KOSTL', 'STORT', 'RAUMN',
]


def query_anlz(
    sap: SAPClient,
    bukrs: str,
    fields: list[str] = None,
    latest_only: bool = True,
) -> list[dict] | dict[tuple, dict]:
    """
    Generic ANLZ (Time-dependent Asset Allocation) query.
    
    Dùng bởi: ZFV0007, ZFV0015 (de lay KOSTL/STORT/RAUMN trong S/4HANA)
    
    Args:
        bukrs: Company Code (required)
        fields: Default ANLZ_FIELDS_DEFAULT
        latest_only: Neu True, return dict {(ANLN1,ANLN2): latest BDATU record}.
                     Neu False, return raw list[dict].
    """
    fields = fields or ANLZ_FIELDS_DEFAULT
    
    try:
        builder = WhereConditionBuilder()
        where = builder.eq('BUKRS', [bukrs])
        rows = sap.read_table('ANLZ', fields, where=where)
        log.info(f"ANLZ loaded: {len(rows)} records (BUKRS={bukrs})")
    except Exception as e:
        log.warning(
            f"ANLZ table not available: {str(e)[:120]}. Returns empty."
        )
        return {} if latest_only else []
    
    if not latest_only:
        return rows
    
    return _filter_latest_by_bdatu(rows, ['ANLN1', 'ANLN2'], 'BDATU')


# ANLV - Insurance data
ANLV_FIELDS_DEFAULT = ['BUKRS', 'ANLN1', 'ANLN2', 'VSART']


def query_anlv(
    sap: SAPClient,
    bukrs: str,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic ANLV (Insurance Data) query.
    
    Dùng bởi: ZFV0007, ZFV0015 (lay VSART cho insurance type)
    
    Returns: raw rows. Caller co the convert thanh map theo nhu cau.
    """
    fields = fields or ANLV_FIELDS_DEFAULT
    
    try:
        builder = WhereConditionBuilder()
        where = builder.eq('BUKRS', [bukrs])
        return sap.read_table('ANLV', fields, where=where)
    except Exception as e:
        log.warning(
            f"ANLV not available: {str(e)[:120]}. VSART se de empty."
        )
        return []


# ANLB - Depreciation terms
ANLB_FIELDS_DEFAULT = [
    'BUKRS', 'ANLN1', 'ANLN2', 'AFABE',
    'AFASL', 'NDJAR', 'NDPER', 'BDATU',
]


def query_anlb(
    sap: SAPClient,
    bukrs: str,
    afabe_list: list[str] = None,
    fields: list[str] = None,
    latest_only: bool = True,
) -> list[dict] | dict[tuple, dict]:
    """
    Generic ANLB (Depreciation Terms) query.
    
    Dùng bởi:
        - ZFV0007 (Fixed Asset Dep): fields cơ bản + filter latest
        - ZFV0015 (Asset Proof): them SCHRW, APROP
    
    Args:
        bukrs: Company Code
        afabe_list: Filter depreciation areas (vd ['01', '30'])
        fields: Override fields can lay
        latest_only: Neu True, return dict {(ANLN1,ANLN2,AFABE): latest_record}.
                     Neu False, return raw list.
    """
    fields = fields or ANLB_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    conditions = [builder.eq('BUKRS', [bukrs])]
    if afabe_list:
        conditions.append(builder.eq('AFABE', afabe_list))
    where = builder.merge(conditions)
    
    rows = sap.read_table('ANLB', fields, where=where)
    
    if not latest_only:
        return rows
    
    result = _filter_latest_by_bdatu(rows, ['ANLN1', 'ANLN2', 'AFABE'], 'BDATU')
    log.info(f"ANLB loaded: {len(result)} unique keys (afabe={afabe_list})")
    return result


# T093B - Currency per depreciation area
T093B_FIELDS_DEFAULT = ['BUKRS', 'AFABE', 'WAERS']


def query_t093b(
    sap: SAPClient,
    bukrs: str,
    afabe_list: list[str] = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Generic T093B (Currency per Dep Area) query.
    
    Dùng bởi: ZFV0007, ZFV0015 (lay WAERS theo AFABE)
    """
    fields = fields or T093B_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    conditions = [builder.eq('BUKRS', [bukrs])]
    if afabe_list:
        conditions.append(builder.eq('AFABE', afabe_list))
    where = builder.merge(conditions)
    
    return sap.read_table('T093B', fields, where=where)


# -----------------------------------------------------------------------------
# C.8 - FI DOCUMENTS (BKPF, BSEG)
# Dùng bởi: ZFV0004, ZFV0015
# -----------------------------------------------------------------------------

BKPF_FIELDS_DEFAULT = [
    'BUKRS', 'BELNR', 'GJAHR',
    'BLART', 'BLDAT', 'BUDAT', 'CPUDT',
    'USNAM', 'WAERS', 'KURSF', 'BSTAT',
]

BSEG_FIELDS_DEFAULT = [
    'BUKRS', 'BELNR', 'GJAHR', 'BUZEI',
    'KOART', 'SHKZG', 'HKONT',
    'KUNNR', 'LIFNR', 'ANLN1', 'ANLN2',
    'KOSTL', 'SGTXT', 'WRBTR', 'DMBTR',
]


def query_bkpf(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    belnr_list: list[str] = None,
    bstat: str = '',
    fields: list[str] = None,
    parse_kursf: bool = True,
    keep_kursf_raw: bool = False,
) -> list[dict]:
    """
    Generic BKPF (Accounting Document Header) query.
    
    Dùng bởi:
        - ZFV0004 (Print Doc): full fields, dung KURSF
        - ZFV0015 (Asset Proof): chi can BELNR + STBLG cho reverse docs
    
    Args:
        bukrs: Company Code
        gjahr: Fiscal Year (string)
        belnr_list: Filter doc numbers (None = all)
        bstat: Filter document status ('' = posted documents only)
        fields: Override fields. Default includes KURSF, BSTAT.
        parse_kursf: Auto parse KURSF Decimal (default True)
        keep_kursf_raw: Keep _KURSF_RAW string field cho overflow detection
                        (ZFV0004 dung de reconstruct tu items khi rate >100)
    """
    fields = fields or BKPF_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [str(gjahr)]),
    ]
    if bstat is not None:
        conditions.append(builder.eq('BSTAT', [bstat]))
    
    if belnr_list:
        if len(belnr_list) <= 30:
            conditions.append(builder.eq('BELNR', belnr_list))
            where = builder.merge(conditions)
            rows = sap.read_table('BKPF', fields, where=where)
        else:
            rows = _batch_query(
                sap, 'BKPF', fields,
                field_name='BELNR',
                values=belnr_list,
                extra_conditions=conditions,
                batch_size=30,
            )
    else:
        where = builder.merge(conditions)
        rows = sap.read_table('BKPF', fields, where=where)
    
    if parse_kursf and 'KURSF' in fields:
        for r in rows:
            raw_kursf = r.get('KURSF', '')
            if keep_kursf_raw:
                r['_KURSF_RAW'] = raw_kursf
            r['KURSF'] = _parse_decimal(raw_kursf)
    
    return rows


def query_bseg(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    belnr_list: list[str] = None,
    anln1_list: list[str] = None,
    fields: list[str] = None,
    parse_amounts: bool = True,
) -> list[dict]:
    """
    Generic BSEG (Accounting Document Item) query.
    
    Dùng bởi:
        - ZFV0004 (Print Doc): query by BELNR list
        - ZFV0015 (Asset Proof): query by ANLN1 list (asset lookup)
    
    Args:
        bukrs: Company Code
        gjahr: Fiscal Year (string)
        belnr_list: Filter doc numbers
        anln1_list: Filter assets (use for asset doc lookup)
        fields: Override fields
        parse_amounts: Auto parse WRBTR, DMBTR
    
    Note: BSEG la table khong lo. Filter qua ANLN1 cho asset lookup
          se ton ~130s/batch. Dung BATCH=100 de toi uu so round-trip.
    """
    fields = fields or BSEG_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [str(gjahr)]),
    ]
    
    # Choose primary filter: ANLN1 OR BELNR
    if anln1_list:
        # Asset-based lookup (ZFV0015 use case)
        rows = _batch_query(
            sap, 'BSEG', fields,
            field_name='ANLN1',
            values=anln1_list,
            extra_conditions=conditions,
            batch_size=100,  # BSEG slow nen batch lon hon
        )
    elif belnr_list:
        # Doc-based lookup (ZFV0004 use case)
        rows = _batch_query(
            sap, 'BSEG', fields,
            field_name='BELNR',
            values=belnr_list,
            extra_conditions=conditions,
            batch_size=30,
        )
    else:
        where = builder.merge(conditions)
        rows = sap.read_table('BSEG', fields, where=where)
    
    if parse_amounts:
        for row in rows:
            if 'WRBTR' in fields:
                row['WRBTR'] = _parse_decimal(row.get('WRBTR', ''))
            if 'DMBTR' in fields:
                row['DMBTR'] = _parse_decimal(row.get('DMBTR', ''))
    
    return rows


# =============================================================================
# =============================================================================
# PART D: SHARED SEMANTIC HELPERS
# =============================================================================
# =============================================================================
# Compose nhieu Layer 1 queries co business logic.
# Dung boi nhieu reports.
# =============================================================================


def get_company_info(sap: SAPClient, bukrs: str) -> dict | None:
    """
    Lay thong tin cong ty: BUKRS + BUTXT + WAERS + NAME1 (qua T001 + ADRC).
    
    Dùng bởi: TẤT CẢ reports.
    
    Returns:
        dict {'bukrs', 'waers', 'name'} hoac None neu khong tim thay.
    """
    t001_rows = query_t001(sap, [bukrs])
    if not t001_rows:
        return None
    
    t001 = t001_rows[0]
    company_name = t001.get('BUTXT', '')
    adrnr = t001.get('ADRNR', '')
    
    if adrnr:
        adrc_rows = query_adrc(sap, [adrnr])
        if adrc_rows:
            # Sort by DATE_FROM desc, lay record moi nhat
            adrc_rows.sort(key=lambda r: r.get('DATE_FROM', ''), reverse=True)
            name1 = adrc_rows[0].get('NAME1', '')
            if name1:
                company_name = name1
    
    return {
        'bukrs': t001.get('BUKRS', ''),
        'waers': t001.get('WAERS', ''),
        'name': company_name,
    }


def get_vendor_names(
    sap: SAPClient,
    lifnr_list: list[str],
) -> dict[str, str]:
    """
    Map LIFNR -> NAME1 qua LFA1 + ADRC join.
    
    Dùng bởi: ZFV0007 (vendor name), ZFV0015 (vendor name display)
    
    Returns:
        dict {LIFNR: NAME1}
    """
    if not lifnr_list:
        return {}
    
    lfa1_rows = query_lfa1(sap, lifnr_list)
    
    lifnr_to_adrnr = {}
    for r in lfa1_rows:
        lifnr = (r.get('LIFNR', '') or '').strip()
        adrnr = (r.get('ADRNR', '') or '').strip()
        if lifnr and adrnr:
            lifnr_to_adrnr[lifnr] = adrnr
    
    if not lifnr_to_adrnr:
        return {}
    
    adrnr_set = sorted(set(lifnr_to_adrnr.values()))
    adrc_rows = query_adrc(sap, adrnr_set, fields=['ADDRNUMBER', 'DATE_FROM', 'NAME1'])
    
    # Lay latest record per ADDRNUMBER
    adrc_rows.sort(key=lambda r: r.get('DATE_FROM', ''), reverse=True)
    adrnr_to_name = {}
    for r in adrc_rows:
        adrnr = (r.get('ADDRNUMBER', '') or '').strip()
        name1 = (r.get('NAME1', '') or '').strip()
        if adrnr and name1 and adrnr not in adrnr_to_name:
            adrnr_to_name[adrnr] = name1
    
    return {
        lifnr: adrnr_to_name.get(adrnr, '')
        for lifnr, adrnr in lifnr_to_adrnr.items()
    }


def get_fs_version_info(sap: SAPClient, versn: str) -> dict | None:
    """
    Lay T011 record cho 1 FS Version (basic + KTOPL).
    
    Dùng bởi: ZFV0001, ZFV0002, ZFV0003, ZFV0010, ZFV0011, ZFV0012
    
    Returns:
        dict {'versn', 'ktopl', 'ergak'} hoac None.
    """
    rows = query_t011(sap, versn=versn)
    if not rows:
        return None
    r = rows[0]
    return {
        'versn': (r.get('VERSN', '') or '').strip(),
        'ktopl': (r.get('KTOPL', '') or '').strip(),
        'ergak': (r.get('ERGAK', '') or '').strip(),
    }


def get_fs_version_tree(sap: SAPClient, versn: str, spras: str = 'E') -> list[dict]:
    """
    Đọc cây FS Version từ SAP: hierarchy + intervals + texts.
    
    Dùng bởi: ZFV0001 (Balance Sheet), ZFV0002 (P&L), ZFV0003 (Expenses List)
    
    Returns:
        List[dict] - mỗi node có: versn, node_id, parent_id, child_id, next_id,
                     tlevel, node_type, ergsl, text, is_summable, sign_flip,
                     account_intervals.
    """
    pc_rows = query_fagl_011pc(sap, versn)
    if not pc_rows:
        raise ValueError(f"FS Version '{versn}' không tồn tại trong FAGL_011PC")

    zc_rows = query_fagl_011zc(sap, versn)
    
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
    """Đọc texts từ FAGL_011QT - probe text field name + language."""
    text_field_candidates = ['TXT45', 'ERGSLT', 'TXT50']
    languages_to_try = list(dict.fromkeys([spras, 'E']))
    
    for text_field in text_field_candidates:
        for lang in languages_to_try:
            try:
                qt_rows = query_fagl_011qt(sap, versn, lang, text_field)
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
    
    log.warning(f"FAGL_011QT: không load được text cho version {versn}")
    return {}


def compute_account_balance(
    glt0_rows: list[dict],
    account: str,
    through_period: int,
) -> tuple[Decimal, Decimal]:
    """
    Tính số dư đầu kỳ + cuối kỳ cho 1 account tu GLT0 rows.
    
    Dùng bởi: ZFV0001 (Balance Sheet)
    
    Args:
        glt0_rows: Rows tu query_glt0() (da parse Decimal)
        account: G/L Account number
        through_period: Period (1-16)
    
    Returns:
        (beginning_balance, closing_balance)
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


def get_asset_master_names(
    sap: SAPClient,
    bukrs: str,
    asset_keys: list[tuple[str, str]],
) -> dict[tuple[str, str], str]:
    """
    Lay TXT50 cho list (ANLN1, ANLN2) tuples tu ANLA.
    
    Dùng bởi: ZFV0004 (Print Doc) - lay asset description trong line items
    
    Returns:
        dict {(anln1, anln2): txt50}
    """
    if not asset_keys:
        return {}
    
    anln1_list = list(set(k[0] for k in asset_keys))
    all_rows = query_anla(
        sap,
        fields=['BUKRS', 'ANLN1', 'ANLN2', 'TXT50'],
        bukrs=bukrs,
        anln1_list=anln1_list,
    )
    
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
# =============================================================================
# PART E: PER-REPORT QUERIES (chỉ dùng cho 1 report)
# =============================================================================
# =============================================================================
# Mỗi sub-section cho 1 report. Functions chi 1 report dung.
# Reports nay van co the dung Part C/D shared queries cho cac table chung.
# =============================================================================


# -----------------------------------------------------------------------------
# E.1 - ZFV0001 (Balance Sheet) specific
# -----------------------------------------------------------------------------
# Cần thêm: TGSB (Business Areas)
# Shared use: T001, ADRC, T011, FAGL_011PC/ZC/QT, T247, GLT0
# -----------------------------------------------------------------------------

TGSB_FIELDS_DEFAULT = ['GSBER']


def query_tgsb(
    sap: SAPClient,
    fields: list[str] = None,
) -> list[dict]:
    """
    Query TGSB (Business Areas).
    
    Dùng bởi: ZFV0001 (Balance Sheet) ONLY.
    """
    fields = fields or TGSB_FIELDS_DEFAULT
    return sap.read_table('TGSB', fields)


# -----------------------------------------------------------------------------
# E.3 - ZFV0003 (Expenses List) specific
# -----------------------------------------------------------------------------
# Shared use: T001, ADRC, T011, FAGL_011PC/ZC/QT, T247, GLT0, SKAT, SKA1
# -----------------------------------------------------------------------------

def get_skat_accounts_in_ranges(
    sap: SAPClient,
    ktopl: str,
    ranges: list[tuple[str, str]],
    spras: str = 'E',
) -> dict[str, str]:
    """
    Lay TAT CA accounts (cung TXT50) trong CoA thuoc cac ranges.
    
    Dùng bởi: ZFV0003 (Expenses List) - expand range thanh full list accounts.
    Tuong duong ABAP NODE_READ_RTN.
    
    Args:
        ranges: List of (from, to) tuples. Vd [('6220000000', '6220990000'), ...]
    
    Returns:
        dict {saknr: txt50} - tat ca accounts thuoc bat ky range nao.
    """
    if not ranges or not ktopl:
        return {}
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('SPRAS', [spras]),
        builder.eq('KTOPL', [ktopl]),
    ]
    
    result: dict[str, str] = {}
    
    for account_from, account_to in ranges:
        if not account_from:
            continue
        if not account_to or account_to == account_from:
            # Single account
            conditions = base_conditions + [builder.eq('SAKNR', [account_from])]
            where = builder.merge(conditions)
            rows = sap.read_table('SKAT', SKAT_FIELDS_DEFAULT, where=where)
        else:
            # Range
            range_conditions = [
                builder.compare('SAKNR', '>=', account_from),
                builder.compare('SAKNR', '<=', account_to),
            ]
            all_conditions = base_conditions + range_conditions
            where = builder.merge(all_conditions)
            rows = sap.read_table('SKAT', SKAT_FIELDS_DEFAULT, where=where)
        
        for row in rows:
            saknr = row.get('SAKNR', '').strip()
            txt50 = row.get('TXT50', '').strip()
            if saknr:
                result[saknr] = txt50
    
    log.info(f"SKAT ranges loaded {len(result)} accounts from {len(ranges)} ranges")
    return result


# -----------------------------------------------------------------------------
# E.4 - ZFV0004 (Print Documents) specific
# -----------------------------------------------------------------------------
# Cần thêm: T003T, KNA1
# Shared use: T001, ADRC, BKPF, BSEG, ANLA, LFA1, SKAT (deps)
# -----------------------------------------------------------------------------

T003T_FIELDS_DEFAULT = ['SPRAS', 'BLART', 'LTEXT']
KNA1_FIELDS_DEFAULT = ['KUNNR', 'ADRNR']


def query_t003t(sap: SAPClient, spras: str = 'E') -> list[dict]:
    """
    Query T003T (Document Type Texts).
    
    Dùng bởi: ZFV0004 (Print Documents) ONLY.
    """
    builder = WhereConditionBuilder()
    where = builder.eq('SPRAS', [spras])
    return sap.read_table('T003T', T003T_FIELDS_DEFAULT, where=where)


def query_kna1(sap: SAPClient, kunnr_list: list[str], fields: list[str] = None) -> list[dict]:
    """
    Query KNA1 (Customer Master) for ADRNR lookup.
    
    Dùng bởi: ZFV0004 (Print Documents) ONLY.
    """
    fields = fields or KNA1_FIELDS_DEFAULT
    if not kunnr_list:
        return []
    
    return _batch_query(
        sap, 'KNA1', fields,
        field_name='KUNNR',
        values=kunnr_list,
        batch_size=30,
    )


def query_bkpf_with_filters(
    sap: SAPClient,
    bukrs: str,
    gjahr: int,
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
    fields: list[str] = None,
) -> list[dict]:
    """
    Query BKPF with SELECT-OPTIONS style filters.
    
    Dùng bởi: ZFV0004 (Print Documents) ONLY.
    
    Wrapper quanh query_bkpf() voi additional Python-side filters.
    """
    fields = fields or BKPF_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [str(gjahr)]),
        builder.eq('BSTAT', ['']),
    ]
    
    # BELNR range filter
    if belnr_from and belnr_to:
        if belnr_from == belnr_to:
            conditions.append(builder.eq('BELNR', [belnr_from]))
        else:
            conditions.append(builder.compare('BELNR', '>=', belnr_from))
            conditions.append(builder.compare('BELNR', '<=', belnr_to))
    elif belnr_from:
        conditions.append(builder.eq('BELNR', [belnr_from]))
    elif belnr_to:
        conditions.append(builder.eq('BELNR', [belnr_to]))
    
    where = builder.merge(conditions)
    rows = sap.read_table('BKPF', fields, where=where)
    
    # Python-side filter for other fields (SELECT-OPTIONS semantics)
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
    
    # Parse KURSF, keep raw for overflow detection
    for r in filtered:
        raw_kursf = r.get('KURSF', '')
        r['_KURSF_RAW'] = raw_kursf
        r['KURSF'] = _parse_decimal(raw_kursf)
    
    log.info(f"BKPF loaded {len(filtered)}/{len(rows)} documents after filter")
    return filtered


# -----------------------------------------------------------------------------
# E.5 - ZFV0005 (Bankroll Status) specific
# -----------------------------------------------------------------------------
# Cần thêm: BSIS, SKB1
# Shared use: T001, ADRC, SKAT
# -----------------------------------------------------------------------------

BSIS_FIELDS_DEFAULT = [
    'BUKRS', 'HKONT', 'GJAHR', 'BELNR', 'BUZEI',
    'BUDAT', 'WAERS', 'SHKZG', 'XNEGP',
    'WRBTR', 'DMBTR',
]

SKB1_FIELDS_DEFAULT = ['BUKRS', 'SAKNR', 'WAERS']


def query_bsis(
    sap: SAPClient,
    bukrs_list: list[str],
    hkont_patterns: list[tuple[str, str]] = None,
    hkont_list: list[str] = None,
    budat_from: str = '',
    budat_to: str = '',
    fields: list[str] = None,
    parse_amounts: bool = True,
) -> list[dict]:
    """
    Query BSIS (Open Items by G/L Account).
    
    Dùng bởi: ZFV0005 (Bankroll Status) ONLY.
    
    Args:
        bukrs_list: List of Company Codes
        hkont_patterns: List of (prefix, mode) - vd [('1111', 'CP'), ('1112', 'CP')]
                        Mode 'CP' (LIKE pattern) or 'EQ' (exact)
        hkont_list: List of exact accounts (alternative to patterns)
        budat_from/budat_to: Posting Date range (YYYYMMDD)
        parse_amounts: Auto parse WRBTR, DMBTR
    """
    fields = fields or BSIS_FIELDS_DEFAULT
    if not bukrs_list:
        return []
    
    builder = WhereConditionBuilder()
    base_conditions = [builder.eq('BUKRS', bukrs_list)]
    
    if budat_from:
        base_conditions.append(builder.compare('BUDAT', '>=', budat_from))
    if budat_to:
        base_conditions.append(builder.compare('BUDAT', '<=', budat_to))
    
    all_rows = []
    
    if hkont_patterns:
        for pattern, mode in hkont_patterns:
            if mode == 'CP':
                pattern_sql = pattern + '%' if not pattern.endswith('%') else pattern
                pattern_cond = builder.compare('HKONT', 'LIKE', pattern_sql)
                conditions = base_conditions + [pattern_cond]
            else:
                conditions = base_conditions + [builder.eq('HKONT', [pattern])]
            where = builder.merge(conditions)
            rows = sap.read_table('BSIS', fields, where=where)
            all_rows.extend(rows)
    elif hkont_list:
        all_rows = _batch_query(
            sap, 'BSIS', fields,
            field_name='HKONT',
            values=hkont_list,
            extra_conditions=base_conditions,
            batch_size=30,
        )
    else:
        where = builder.merge(base_conditions)
        all_rows = sap.read_table('BSIS', fields, where=where)
    
    # Dedupe
    seen = set()
    deduped = []
    for r in all_rows:
        key = (r.get('BUKRS', ''), r.get('BELNR', ''),
               r.get('GJAHR', ''), r.get('BUZEI', ''))
        if key not in seen:
            seen.add(key)
            deduped.append(r)
    
    if parse_amounts:
        for row in deduped:
            row['WRBTR'] = _parse_decimal(row.get('WRBTR', ''))
            row['DMBTR'] = _parse_decimal(row.get('DMBTR', ''))
    
    log.info(
        f"BSIS loaded {len(deduped)} rows "
        f"(from {len(all_rows)} raw, {len(hkont_patterns or [])} patterns)"
    )
    return deduped


def query_skb1(
    sap: SAPClient,
    bukrs: str,
    saknr_list: list[str],
    fields: list[str] = None,
) -> list[dict]:
    """
    Query SKB1 (G/L Account in Company Code) - lay account currency.
    
    Dùng bởi: ZFV0005 (Bankroll Status) ONLY.
    """
    fields = fields or SKB1_FIELDS_DEFAULT
    if not saknr_list:
        return []
    
    builder = WhereConditionBuilder()
    return _batch_query(
        sap, 'SKB1', fields,
        field_name='SAKNR',
        values=saknr_list,
        extra_conditions=[builder.eq('BUKRS', [bukrs])],
        batch_size=30,
    )


# -----------------------------------------------------------------------------
# E.6 - ZFV0007 (Fixed Asset Depreciation) specific
# -----------------------------------------------------------------------------
# Cần thêm: ANLC, ANLP, ANLBZW, T087T
# Shared use: T001, ADRC, ANLA, ANLZ, ANLV, ANLB, T093B, LFA1
# -----------------------------------------------------------------------------

ANLC_FIELDS_DEFAULT = [
    'BUKRS', 'ANLN1', 'ANLN2', 'AFABE', 'GJAHR',
    'KANSW', 'ANSWL', 'KNAFA', 'NAFAG',
]

ANLP_FIELDS_DEFAULT = [
    'BUKRS', 'ANLN1', 'ANLN2', 'AFBNR', 'GJAHR',
    'PERAF', 'AFABER', 'NAFAZ',
]

T087T_FIELDS_DEFAULT = ['SPRAS', 'ORDNR', 'ORD4X', 'ORDTX']


def query_anlc(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    afabe_list: list[str],
    fields: list[str] = None,
    parse_amounts: bool = True,
) -> list[dict]:
    """
    Query ANLC (Asset Values per Year).
    
    Dùng bởi: ZFV0007 (Fixed Asset Depreciation) ONLY.
    """
    fields = fields or ANLC_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [gjahr]),
        builder.eq('AFABE', afabe_list),
    ]
    where = builder.merge(conditions)
    rows = sap.read_table('ANLC', fields, where=where)
    
    if parse_amounts:
        amount_fields = ['KANSW', 'ANSWL', 'KNAFA', 'NAFAG']
        for r in rows:
            for f in amount_fields:
                if f in fields:
                    r[f] = _parse_decimal(r.get(f, ''))
    
    return rows


def query_anlp(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    period: str,
    afaber_list: list[str],
    afbnr: str = '01',
    fields: list[str] = None,
    parse_amounts: bool = True,
) -> list[dict]:
    """
    Query ANLP (Periodic Depreciation Values).
    
    Dùng bởi: ZFV0007 (Fixed Asset Depreciation) ONLY.
    
    Loads ALL periods 1..period for YTD calc.
    """
    fields = fields or ANLP_FIELDS_DEFAULT
    try:
        period_int = int(period)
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
        rows = sap.read_table('ANLP', fields, where=where)
    except Exception as e:
        log.warning(f"ANLP query failed: {str(e)[:120]}")
        return []
    
    if parse_amounts and 'NAFAZ' in fields:
        for r in rows:
            r['NAFAZ'] = _parse_decimal(r.get('NAFAZ', ''))
    
    return rows


def query_anlbzw(
    sap: SAPClient,
    bukrs: str,
    afabe: str,
    bgjahr: str = '9999',
) -> dict[tuple, dict]:
    """
    Query ANLBZW (Asset-specific Base Values).
    
    Dùng bởi: ZFV0007 (Fixed Asset Depreciation) ONLY.
    
    KNOWN LIMITATION - BZWPRZ RFC truncation:
        BZWPRZ field type DEC(15,13). RFC_READ_TABLE truncates to 15 chars,
        causing integer part to be replaced with '*' overflow marker.
        Verified via SE16N:
          SE16N: BZWPRZ = '32.1958525345622' (16 chars, full value)
          RFC:   '0.1958525345622' (15 chars, integer part LOST)
        
        Recovery strategy: Batch range queries (WHERE BZWPRZ >= N AND BZWPRZ < N+1)
        for N in 0..99 to recover integer part.
        
        IMPORTANT: Uses a SINGLE read_table call to load keys + BZWPRZ together.
        Previous split (keys via RFC_READ_TABLE + BZWPRZ via BBP_RFC_READ_TABLE +
        positional merge) was unsafe if 2 RFC functions returned rows in different
        order.
    
    V010 system limitations:
        - V010 chi support: BUKRS, ANLN1, ANLN2, AFABE, BGJAHR, BZWPRZ
        - BDATU, BZWERTART, BZWBETR not available (FIELD_NOT_VALID)
    
    Returns:
        dict {(ANLN1, ANLN2): {'BZWPRZ': Decimal, 'BZWBETR': Decimal, 'record_count': int}}
    """
    # SINGLE QUERY: load all 6 fields at once via read_table.
    # 
    # Rationale: Previous version split into 2 steps (keys + BZWPRZ alone via
    # BBP_RFC_READ_TABLE) and merged by INDEX position. If 2 RFC calls return
    # rows in different order, BZWPRZ gets assigned to WRONG asset → huge errors.
    # Single read_table call guarantees row order = SAP's natural order; no
    # positional merge risk.
    #
    # read_table internally batches fields into chunks (default 15 fields per
    # chunk) and merges by WA string concatenation - which IS safe because it's
    # within ONE RFC_READ_TABLE call per WHERE, returning same row set/order.
    try:
        builder = WhereConditionBuilder()
        conditions = [
            builder.eq('BUKRS', [bukrs]),
            builder.eq('AFABE', [afabe]),
            builder.eq('BGJAHR', [bgjahr]),
        ]
        where = builder.merge(conditions)
        all_fields = ['BUKRS', 'ANLN1', 'ANLN2', 'AFABE', 'BGJAHR', 'BZWPRZ']
        rows = sap.read_table('ANLBZW', all_fields, where=where)
    except Exception as e:
        log.warning(f"ANLBZW query failed: {str(e)[:120]}")
        return {}
    
    if not rows:
        log.info("ANLBZW: no records found")
        return {}
    
    # Parse BZWPRZ
    for r in rows:
        r['BZWPRZ'] = _parse_decimal(r.get('BZWPRZ', ''))
    
    # Build dict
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
            'BZWBETR': Decimal('0'),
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


def query_t087t(
    sap: SAPClient,
    ordnr: str,
    spras: str = 'E',
    fields: list[str] = None,
) -> dict[str, str]:
    """
    Query T087T (Evaluation Group Text).
    
    Dùng bởi: ZFV0007 (Fixed Asset Depreciation) ONLY.
    
    Returns:
        dict {ORD4X: ORDTX}
    """
    fields = fields or T087T_FIELDS_DEFAULT
    try:
        builder = WhereConditionBuilder()
        conditions = [
            builder.eq('SPRAS', [spras]),
            builder.eq('ORDNR', [ordnr]),
        ]
        where = builder.merge(conditions)
        rows = sap.read_table('T087T', fields, where=where)
    except Exception as e:
        log.warning(f"T087T query failed: {str(e)[:120]}")
        return {}
    
    result = {}
    for r in rows:
        ord4x = r.get('ORD4X', '').strip()
        ordtx = r.get('ORDTX', '').strip()
        if ord4x:
            result[ord4x] = ordtx
    return result


# -----------------------------------------------------------------------------
# E.7 - ZFV0010 (Expense Detail CCA) specific
# -----------------------------------------------------------------------------
# Cần thêm: ONRKS, COSP, COSS, CSKT, SKA1
# Shared use: T001, ADRC, T011, SKAT
# -----------------------------------------------------------------------------

ONRKS_FIELDS_DEFAULT = ['OBJNR', 'KOSTL', 'KOKRS']

COSP_KEY_FIELDS = ['OBJNR', 'KSTAR', 'VRGNG']
COSP_WKG_FIELDS = [f'WKG{p:03d}' for p in range(1, 13)]
COSP_FIELDS_DEFAULT = COSP_KEY_FIELDS + COSP_WKG_FIELDS

COSS_FIELDS_DEFAULT = COSP_FIELDS_DEFAULT  # Same structure

CSKT_FIELDS_DEFAULT = ['SPRAS', 'KOKRS', 'KOSTL', 'DATBI', 'KTEXT']

SKA1_FIELDS_DEFAULT = ['KTOPL', 'SAKNR', 'BILKT']


def query_onrks(
    sap: SAPClient,
    kokrs: str,
    kostl_from: str = '',
    kostl_to: str = '',
    fields: list[str] = None,
) -> list[dict]:
    """
    Query ONRKS (Object Number Index, Cost Center).
    
    Dùng bởi: ZFV0010 (Expense Detail CCA) ONLY.
    """
    fields = fields or ONRKS_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    conditions = [builder.eq('KOKRS', [kokrs])]
    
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
    return sap.read_table('ONRKS', fields, where=where)


def query_cosp(
    sap: SAPClient,
    objnr_list: list[str],
    gjahr: str,
    lednr: str = '00',
    wrttp: str = '04',
    versn: str = '000',
    vrgng: str = 'COIN',
    fields: list[str] = None,
    parse_amounts: bool = True,
) -> list[dict]:
    """
    Query COSP (External Postings).
    
    Dùng bởi: ZFV0010 (Expense Detail CCA) ONLY.
    """
    fields = fields or COSP_FIELDS_DEFAULT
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
    
    all_rows = _batch_query(
        sap, 'COSP', fields,
        field_name='OBJNR',
        values=objnr_list,
        extra_conditions=base_conditions,
        batch_size=30,
    )
    
    if parse_amounts:
        for row in all_rows:
            for f in COSP_WKG_FIELDS:
                if f in fields:
                    row[f] = _parse_decimal(row.get(f, ''))
    
    return all_rows


def query_coss(
    sap: SAPClient,
    objnr_list: list[str],
    gjahr: str,
    lednr: str = '00',
    wrttp: str = '04',
    versn: str = '000',
    vrgng: str = 'RKIV',
    fields: list[str] = None,
    parse_amounts: bool = True,
) -> list[dict]:
    """
    Query COSS (Internal Postings) - giống COSP nhưng VRGNG='RKIV'.
    
    Dùng bởi: ZFV0010 (Expense Detail CCA) ONLY.
    """
    return query_cosp(sap, objnr_list, gjahr, lednr, wrttp, versn, vrgng, fields, parse_amounts)


def query_cskt(
    sap: SAPClient,
    kokrs: str,
    kostl_list: list[str],
    datbi_min: str = '',
    spras: str = 'E',
    fields: list[str] = None,
) -> list[dict]:
    """
    Query CSKT (Cost Center Texts).
    
    Dùng bởi: ZFV0010 (Expense Detail CCA) ONLY.
    """
    fields = fields or CSKT_FIELDS_DEFAULT
    if not kostl_list:
        return []
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('SPRAS', [spras]),
        builder.eq('KOKRS', [kokrs]),
    ]
    if datbi_min:
        base_conditions.append(builder.compare('DATBI', '>=', datbi_min))
    
    return _batch_query(
        sap, 'CSKT', fields,
        field_name='KOSTL',
        values=kostl_list,
        extra_conditions=base_conditions,
        batch_size=30,
    )


def get_ska1_bilkt(
    sap: SAPClient,
    ktopl: str,
    saknr_list: list[str],
) -> dict[str, str]:
    """
    Lay BILKT (Group Account Number) tu SKA1 cho list KSTAR.
    
    Dùng bởi: ZFV0010 (Expense Detail CCA) ONLY.
    
    Convert Company Account Number -> Group Account Number.
    """
    if not saknr_list or not ktopl:
        return {}
    
    builder = WhereConditionBuilder()
    rows = _batch_query(
        sap, 'SKA1', SKA1_FIELDS_DEFAULT,
        field_name='SAKNR',
        values=saknr_list,
        extra_conditions=[builder.eq('KTOPL', [ktopl])],
        batch_size=30,
    )
    
    result = {}
    for r in rows:
        saknr = r.get('SAKNR', '').strip()
        bilkt = r.get('BILKT', '').strip()
        if saknr and bilkt:
            result[saknr] = bilkt
    
    log.info(f"SKA1 BILKT mapping loaded: {len(result)} accounts")
    return result


# -----------------------------------------------------------------------------
# E.8 - ZFV0011 (Expense Detail PCA) specific
# -----------------------------------------------------------------------------
# Cần thêm: CEPCT
# Shared use: T001, ADRC, T011, GLPCT, SKAT
# -----------------------------------------------------------------------------

CEPCT_FIELDS_DEFAULT = ['SPRAS', 'PRCTR', 'DATBI', 'KOKRS', 'KTEXT']


def query_cepct(
    sap: SAPClient,
    kokrs: str,
    prctr_list: list[str],
    datbi_min: str = '',
    spras: str = 'E',
    fields: list[str] = None,
) -> list[dict]:
    """
    Query CEPCT (Profit Center Texts).
    
    Dùng bởi: ZFV0011 (Expense Detail PCA) ONLY.
    """
    fields = fields or CEPCT_FIELDS_DEFAULT
    if not prctr_list:
        return []
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('SPRAS', [spras]),
        builder.eq('KOKRS', [kokrs]),
    ]
    if datbi_min:
        base_conditions.append(builder.compare('DATBI', '>=', datbi_min))
    
    return _batch_query(
        sap, 'CEPCT', fields,
        field_name='PRCTR',
        values=prctr_list,
        extra_conditions=base_conditions,
        batch_size=30,
    )


def get_glpct_pca_summed(
    sap: SAPClient,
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
    GLPCT PCA-flavor: sum HSL01..HSL12 trong period range + filter RHOART.
    
    Dùng bởi: ZFV0011 (Expense Detail PCA) ONLY.
    
    Returns:
        List[dict] voi RPRCTR, RACCT, RHOART, AMOUNT (Decimal sum).
        Chi tra ve rows co AMOUNT != 0 (ABAP CHECK NOT WKL-EXIST IS INITIAL).
    """
    # Use shared query_glpct for the raw fetch
    fields = (
        ['RLDNR', 'RRCTY', 'RVERS', 'RYEAR', 'RPMAX',
         'RPRCTR', 'RHOART', 'RFAREA', 'KOKRS', 'RACCT'] +
        [f'HSL{i:02d}' for i in range(1, 13)]
    )
    
    rows = query_glpct(
        sap, fields,
        rldnr=rldnr, rrcty=rrcty, rvers=rvers,
        ryear=gjahr, kokrs=kokrs, rpmax=rpmax,
    )
    
    # Filter PRCTR range (Python-side)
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
    
    # Sum HSL fields in range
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
        
        if not has_value:
            continue
        
        result.append({
            'RPRCTR': r.get('RPRCTR', '').strip(),
            'RACCT': r.get('RACCT', '').strip(),
            'RHOART': r.get('RHOART', '').strip(),
            'AMOUNT': amount,
        })
    
    log.info(
        f"GLPCT PCA loaded: {len(rows)} raw rows, {len(result)} non-zero "
        f"(period {monat_from}-{monat_to})"
    )
    return result


# -----------------------------------------------------------------------------
# E.9 - ZFV0012 (Profit Center Increase/Decrease) specific
# -----------------------------------------------------------------------------
# Cần thêm: SETHEADER, SETHEADERT, SETNODE, SETLEAF, TKA02
# Shared use: T001, ADRC, T011, GLPCT, CEPC
# -----------------------------------------------------------------------------

SETHEADERT_FIELDS_DEFAULT = ['SETCLASS', 'SUBCLASS', 'SETNAME', 'LANGU', 'DESCRIPT']

SETNODE_FIELDS_DEFAULT = [
    'SETCLASS', 'SUBCLASS', 'SETNAME', 'LINEID',
    'SUBSETCLS', 'SUBSETSCLS', 'SUBSETNAME',
]

SETLEAF_FIELDS_DEFAULT = [
    'SETCLASS', 'SUBCLASS', 'SETNAME', 'LINEID',
    'VALSIGN', 'VALOPTION', 'VALFROM', 'VALTO',
]

TKA02_FIELDS_DEFAULT = ['BUKRS', 'GSBER', 'KOKRS']

CEPC_FULL_FIELDS = ['PRCTR', 'DATBI', 'DATAB', 'KOKRS']


def get_tka02_kokrs(sap: SAPClient, bukrs: str) -> str:
    """
    Lay Controlling Area (KOKRS) cua 1 Company Code tu TKA02.
    
    Dùng bởi: ZFV0012 (PC Inc/Dec) ONLY.
    
    Returns: KOKRS string. Fallback ve bukrs neu khong tim duoc.
    """
    builder = WhereConditionBuilder()
    where = builder.eq('BUKRS', [bukrs])
    rows = sap.read_table('TKA02', TKA02_FIELDS_DEFAULT, where=where)
    
    if rows:
        kokrs = rows[0].get('KOKRS', '').strip()
        if kokrs:
            log.info(f"TKA02: BUKRS={bukrs} -> KOKRS={kokrs}")
            return kokrs
    
    log.warning(f"TKA02: BUKRS={bukrs} khong tim duoc KOKRS, fallback = bukrs")
    return bukrs


def get_set_all_descriptions(
    sap: SAPClient,
    setclass: str,
    subclass: str,
    spras: str = 'E',
) -> dict[str, str]:
    """
    Lay description cua TAT CA groups trong 1 SETCLASS+SUBCLASS.
    
    Dùng bởi: ZFV0012 (PC Inc/Dec) ONLY.
    
    Returns: dict {setname: description}
    """
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('SETCLASS', [setclass]),
        builder.eq('SUBCLASS', [subclass]),
        builder.eq('LANGU', [spras]),
    ]
    where = builder.merge(conditions)
    rows = sap.read_table('SETHEADERT', SETHEADERT_FIELDS_DEFAULT, where=where)
    
    result = {}
    for r in rows:
        name = r.get('SETNAME', '').strip()
        desc = r.get('DESCRIPT', '').strip()
        if name:
            result[name] = desc
    
    log.info(f"SETHEADERT loaded: {len(result)} group descriptions")
    return result


def load_profit_center_hierarchy(
    sap: SAPClient,
    kokrs: str,
    setname: str,
    setclass: str = '0106',
    spras: str = 'E',
) -> dict:
    """
    Load cay Profit Center Group hierarchy tu SETNODE + SETLEAF + SETHEADERT.
    
    Dùng bởi: ZFV0012 (PC Inc/Dec) ONLY.
    
    Returns:
        dict {'root', 'descriptions', 'children', 'leaves'}
    """
    builder = WhereConditionBuilder()
    
    # 1. SETNODE
    node_conditions = [
        builder.eq('SETCLASS', [setclass]),
        builder.eq('SUBCLASS', [kokrs]),
    ]
    node_where = builder.merge(node_conditions)
    node_rows = sap.read_table('SETNODE', SETNODE_FIELDS_DEFAULT, where=node_where)
    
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
    
    children_sorted: dict[str, list[str]] = {}
    for parent, lst in children.items():
        lst.sort(key=lambda x: x[0])
        children_sorted[parent] = [name for _, name in lst]
    
    log.info(f"SETNODE: {len(node_rows)} parent-child edges")
    
    # 2. SETLEAF
    leaf_conditions = [
        builder.eq('SETCLASS', [setclass]),
        builder.eq('SUBCLASS', [kokrs]),
    ]
    leaf_where = builder.merge(leaf_conditions)
    leaf_rows = sap.read_table('SETLEAF', SETLEAF_FIELDS_DEFAULT, where=leaf_where)
    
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
        
        if valsign and valsign != 'I':
            continue
        
        if gname and valfrom:
            if valoption != 'BT' or not valto:
                valto = valfrom
            leaves.setdefault(gname, []).append((valfrom, valto))
    
    log.info(f"SETLEAF: {len(leaf_rows)} leaf rows, {len(leaves)} groups have intervals")
    
    # 3. Descriptions
    descriptions = get_set_all_descriptions(sap, setclass, kokrs, spras)
    
    return {
        'root': setname,
        'descriptions': descriptions,
        'children': children_sorted,
        'leaves': leaves,
    }


def get_glpct_full_summed(
    sap: SAPClient,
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
    GLPCT full: load HSL + MSL fields, sum trong period range.
    
    Dùng bởi: ZFV0012 (PC Inc/Dec) ONLY.
    
    GLPCT có 2 loại records:
      - STAGR='A000' (or matching stagr param): MSL fields chứa production quantity
      - STAGR='' hoặc khác: HSL fields chứa regular accounting amount
    
    ZFV0012 cần CẢ 2 loại để build report:
      - MSL records → Production amount row (A000)
      - HSL records → các Account Group rows (B100-00, C000-00, ...)
    
    IMPORTANT: `stagr` parameter is kept for backwards compatibility/documentation,
    but is NOT used as SAP WHERE filter (would lose HSL records). Caller phân biệt
    2 loại records bằng cách check STAGR field trong return data.
    
    Returns:
        List[dict] voi RBUKRS, RPRCTR, KOKRS, RACCT, STAGR, AMOUNT_HSL, AMOUNT_MSL.
    """
    fields = (
        ['RLDNR', 'RRCTY', 'RVERS', 'RYEAR'] +
        ['RBUKRS', 'RPRCTR', 'KOKRS', 'RACCT', 'STAGR'] +
        [f'HSL{i:02d}' for i in range(1, 13)] +
        [f'MSL{i:02d}' for i in range(1, 13)]
    )
    
    # FIX: KHÔNG pass stagr xuống query_glpct vì sẽ loại bỏ HSL records.
    # Caller (zfv0012) tự phân biệt MSL vs HSL theo STAGR field trong result.
    rows = query_glpct(
        sap, fields,
        rldnr=rldnr, rrcty=rrcty, rvers=rvers,
        ryear=gjahr, bukrs=bukrs, kokrs=kokrs,
    )
    
    result = []
    for r in rows:
        amount_hsl = Decimal('0')
        amount_msl = Decimal('0')
        for period in range(monat_from, monat_to + 1):
            amount_hsl += _parse_decimal(r.get(f'HSL{period:02d}', ''))
            amount_msl += _parse_decimal(r.get(f'MSL{period:02d}', ''))
        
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
        f"GLPCT (full) loaded: {len(rows)} raw, {len(result)} non-zero "
        f"(period {monat_from}-{monat_to})"
    )
    return result


def get_cepc_for_groups(
    sap: SAPClient,
    kokrs: str,
    valid_from: str,
    valid_to: str,
) -> list[dict]:
    """
    Lay CEPC trong 1 KOKRS, filter validity overlap voi period.
    
    Dùng bởi: ZFV0012 (PC Inc/Dec) ONLY.
    
    Args:
        valid_from: First day of period (YYYYMMDD)
        valid_to: Last day of period (YYYYMMDD)
    
    Returns: CEPC records co validity overlap voi period.
    """
    rows = query_cepc(sap, kokrs=kokrs, fields=CEPC_FULL_FIELDS)
    
    filtered = []
    seen_prctr = set()
    for r in rows:
        prctr = r.get('PRCTR', '').strip()
        datbi = r.get('DATBI', '').strip()
        datab = r.get('DATAB', '').strip()
        
        if not prctr or not datab or not datbi:
            continue
        
        overlap = (
            (datab <= valid_from <= datbi) or
            (datab <= valid_to <= datbi) or
            (valid_from <= datab and datbi <= valid_to)
        )
        if not overlap:
            continue
        
        if prctr in seen_prctr:
            continue
        seen_prctr.add(prctr)
        
        filtered.append({
            'PRCTR': prctr,
            'DATBI': datbi,
            'DATAB': datab,
            'KOKRS': r.get('KOKRS', '').strip(),
        })
    
    filtered.sort(key=lambda x: x['PRCTR'])
    log.info(f"CEPC valid in period: {len(filtered)} unique PCs (from {len(rows)} raw)")
    return filtered


# -----------------------------------------------------------------------------
# E.10 - ZFV0015 (Asset Proof List) specific
# -----------------------------------------------------------------------------
# Cần thêm: ANEK, ANEP, ANEA, TABWT, BKPF asset reverse, BSEG asset lookup
# Shared use: T001, ADRC, ANLA, ANLZ, ANLV, ANLB, T093B, LFA1
# -----------------------------------------------------------------------------

ANEK_FIELDS_CORE = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'GJAHR', 'LNRAN', 'MONAT',
    'BZDAT', 'BUDAT', 'BLDAT', 'BELNR',
]

ANEK_FIELDS_OPTIONAL = ['AWREF', 'AWORG']

ANEP_FIELDS_DEFAULT = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'GJAHR', 'LNRAN', 'AFABE',
    'BWASL', 'ANBTR', 'BELNR',
]

ANEA_FIELDS_DEFAULT = [
    'BUKRS', 'ANLN1', 'ANLN2',
    'GJAHR', 'LNRAN', 'AFABE',
    'NAFAV',
]

TABWT_FIELDS_DEFAULT = ['SPRAS', 'BWASL', 'BWATXT']

BKPF_ASSET_FIELDS = ['BUKRS', 'GJAHR', 'BELNR', 'STBLG']


def query_anek(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    monat: str = None,
    fields: list[str] = None,
    probe_optional: bool = True,
) -> list[dict]:
    """
    Query ANEK (Document Header Asset Posting).
    
    Dùng bởi: ZFV0015 (Asset Proof List) ONLY.
    
    Args:
        probe_optional: Neu True, thu them AWREF/AWORG (co the fail trong V010)
    """
    fields = fields or ANEK_FIELDS_CORE
    builder = WhereConditionBuilder()
    
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [gjahr]),
    ]
    if monat:
        conditions.append(builder.eq('MONAT', [monat]))
    where = builder.merge(conditions)
    
    rows = sap.read_table('ANEK', fields, where=where)
    log.info(f"ANEK core loaded: {len(rows)} doc headers")
    
    if not rows or not probe_optional:
        return rows
    
    # Probe optional fields (AWREF, AWORG)
    row_index = {}
    for r in rows:
        key = (
            r.get('BUKRS', '').strip(),
            r.get('ANLN1', '').strip(),
            r.get('ANLN2', '').strip(),
            r.get('GJAHR', '').strip(),
            r.get('LNRAN', '').strip(),
        )
        row_index[key] = r
        for f in ANEK_FIELDS_OPTIONAL:
            r.setdefault(f, '')
    
    try:
        opt_fields = ['BUKRS', 'ANLN1', 'ANLN2', 'GJAHR', 'LNRAN'] + ANEK_FIELDS_OPTIONAL
        opt_rows = sap.read_table('ANEK', opt_fields, where=where)
        for opt_r in opt_rows:
            key = (
                opt_r.get('BUKRS', '').strip(),
                opt_r.get('ANLN1', '').strip(),
                opt_r.get('ANLN2', '').strip(),
                opt_r.get('GJAHR', '').strip(),
                opt_r.get('LNRAN', '').strip(),
            )
            if key in row_index:
                for fld in ANEK_FIELDS_OPTIONAL:
                    val = opt_r.get(fld, '')
                    if val:
                        row_index[key][fld] = val
    except Exception as e:
        log.warning(f"ANEK optional batch failed: {str(e)[:100]}")
    
    return rows


def query_anep(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    afabe_list: list[str] = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Query ANEP (Asset Line Items).
    
    Dùng bởi: ZFV0015 (Asset Proof List) ONLY.
    """
    fields = fields or ANEP_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [gjahr]),
    ]
    if afabe_list:
        conditions.append(builder.eq('AFABE', afabe_list))
    where = builder.merge(conditions)
    return sap.read_table('ANEP', fields, where=where)


def query_anea(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    afabe_list: list[str] = None,
    fields: list[str] = None,
) -> list[dict]:
    """
    Query ANEA (Asset Depreciation Amounts).
    
    Dùng bởi: ZFV0015 (Asset Proof List) ONLY.
    """
    fields = fields or ANEA_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [gjahr]),
    ]
    if afabe_list:
        conditions.append(builder.eq('AFABE', afabe_list))
    where = builder.merge(conditions)
    
    try:
        return sap.read_table('ANEA', fields, where=where)
    except Exception as e:
        log.warning(f"ANEA query failed: {str(e)[:120]}")
        return []


def get_anepv_data(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    afabe_list: list[str] = None,
) -> list[dict]:
    """
    Load ANEPV-equivalent: ANEP + ANEA joined.
    
    Dùng bởi: ZFV0015 (Asset Proof List) ONLY.
    
    ANEPV la VIEW trong SAP - khong RFC-readable (TABLE_NOT_AVAILABLE).
    Solution: query ANEP + ANEA separately + join Python.
    
    Returns:
        list of dict voi ANEP fields + NAFAV tu ANEA (default '0' neu khong co)
    """
    anep_rows = query_anep(sap, bukrs, gjahr, afabe_list)
    if not anep_rows:
        return []
    
    anea_rows = query_anea(sap, bukrs, gjahr, afabe_list)
    
    # Index ANEA by key
    anea_map: dict[tuple, str] = {}
    for r in anea_rows:
        key = (
            r.get('BUKRS', '').strip(),
            r.get('ANLN1', '').strip(),
            r.get('ANLN2', '').strip(),
            r.get('GJAHR', '').strip(),
            r.get('LNRAN', '').strip(),
            r.get('AFABE', '').strip(),
        )
        anea_map[key] = r.get('NAFAV', '0') or '0'
    
    # Merge
    result = []
    matched = 0
    for r in anep_rows:
        key = (
            r.get('BUKRS', '').strip(),
            r.get('ANLN1', '').strip(),
            r.get('ANLN2', '').strip(),
            r.get('GJAHR', '').strip(),
            r.get('LNRAN', '').strip(),
            r.get('AFABE', '').strip(),
        )
        nafav = anea_map.get(key, '0')
        if nafav and nafav != '0':
            matched += 1
        r['NAFAV'] = nafav
        result.append(r)
    
    log.info(f"ANEP+ANEA merged: {matched}/{len(result)} rows have NAFAV")
    return result


def query_tabwt(
    sap: SAPClient,
    spras: str = 'E',
    fields: list[str] = None,
) -> list[dict]:
    """
    Query TABWT (Asset Transaction Type Texts).
    
    Dùng bởi: ZFV0015 (Asset Proof List) ONLY.
    """
    fields = fields or TABWT_FIELDS_DEFAULT
    builder = WhereConditionBuilder()
    where = builder.eq('SPRAS', [spras])
    return sap.read_table('TABWT', fields, where=where)


def get_bkpf_reverse_docs(
    sap: SAPClient,
    bukrs: str,
    gjahr: str,
    belnr_list: list[str],
) -> dict[str, str]:
    """
    Lookup STBLG (reverse doc number) cho list BELNR.
    
    Dùng bởi: ZFV0015 (Asset Proof List) ONLY.
    
    Returns: dict {BELNR: STBLG} - chi mappings co STBLG khac rong.
    """
    if not belnr_list:
        return {}
    
    builder = WhereConditionBuilder()
    base_conditions = [
        builder.eq('BUKRS', [bukrs]),
        builder.eq('GJAHR', [gjahr]),
    ]
    
    all_rows = _batch_query(
        sap, 'BKPF', BKPF_ASSET_FIELDS,
        field_name='BELNR',
        values=belnr_list,
        extra_conditions=base_conditions,
        batch_size=30,
    )
    
    result = {}
    for r in all_rows:
        belnr = r.get('BELNR', '').strip()
        stblg = r.get('STBLG', '').strip()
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
    
    Dùng bởi: ZFV0015 (Asset Proof List) ONLY.
    
    Trong V010 S/4HANA system:
        - ANEK.BELNR va ANEP.BELNR la INTERNAL asset doc (vd '0000000030')
        - FI doc that su nam trong BSEG (vd '4000000046')
        - BSEG co cot ANLN1/ANLN2 link truc tiep den asset
    
    Returns:
        dict {(anln1, anln2, anbwa): fi_belnr}
        Co the fallback (anln1, anln2) neu khong tim duoc (anln1, anln2, anbwa).
    """
    if not anln1_list:
        return {}
    unique_anln1 = sorted(set(a for a in anln1_list if a))
    if not unique_anln1:
        return {}
    
    BSEG_PRIMARY = [
        'BUKRS', 'BELNR', 'GJAHR', 'BUZEI',
        'ANLN1', 'ANLN2', 'ANBWA', 'DMBTR',
    ]
    BSEG_FALLBACK = [
        'BUKRS', 'BELNR', 'GJAHR', 'BUZEI',
        'ANLN1', 'ANLN2', 'DMBTR',
    ]
    
    builder = WhereConditionBuilder()
    
    BATCH = 100
    all_rows = []
    fields_used = BSEG_PRIMARY
    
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
            log.warning(f"BSEG query failed with primary fields: {err_msg}")
            if fields_used == BSEG_PRIMARY:
                fields_used = BSEG_FALLBACK
                try:
                    chunk = sap.read_table('BSEG', fields_used, where=where)
                    all_rows.extend(chunk)
                    log.info("BSEG query: using fallback fields (no ANBWA)")
                except Exception as e2:
                    log.warning(f"BSEG fallback also failed: {str(e2)[:120]}")
                    return {}
            else:
                return {}
    
    mapping: dict[tuple, str] = {}
    for r in all_rows:
        anln1 = (r.get('ANLN1', '') or '').strip()
        anln2 = (r.get('ANLN2', '') or '').strip()
        anbwa = (r.get('ANBWA', '') or '').strip()
        belnr = (r.get('BELNR', '') or '').strip()
        
        if not (anln1 and belnr):
            continue
        if anbwa:
            mapping.setdefault((anln1, anln2, anbwa), belnr)
        mapping.setdefault((anln1, anln2), belnr)
    
    log.info(
        f"BSEG asset->FI doc mapping: {len(mapping)} entries "
        f"from {len(all_rows)} BSEG rows (queried {len(unique_anln1)} assets, "
        f"elapsed={time.time()-t_start:.1f}s)"
    )
    return mapping

