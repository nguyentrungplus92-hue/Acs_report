"""
=============================================================================
  CORE FRAMEWORK - Shared logic cho mọi SAP report
=============================================================================

File này chứa TẤT CẢ logic dùng chung cho mọi FI report.

Cấu trúc trong file:
  1. EXCEPTIONS          - Custom exception classes
  2. FISCAL CALENDAR     - Năm tài chính Nhật (tháng 4 → 3 năm sau)
  3. COMPANY INFO        - Lấy info công ty qua RFC (T001 + ADRC)
  4. GLT0 AGGREGATOR     - Đọc & tính số dư qua RFC (Balance Sheet)
  5. GLPCT AGGREGATOR    - Đọc & tính số dư từ Profit Center (P&L)
  6. CEPC SERVICE        - Profit Center Master Data
  7. FS VERSION          - Đọc cây Financial Statement
  8. BASE REPORT         - Template method cho mọi report (abstract)
  9. RENDERERS           - HTML, PDF, Excel renderers
 10. T011 + SKAT         - Chart of Accounts info + G/L Account texts (cho ZFV0003)
 11. BKPF/BSEG/T003T/PARTNER - Document Print services (cho ZFV0004)
 12. GLT0 (RAW) + BSIS + SKB1 - Bankroll services (cho ZFV0005)
 13. SKA1 BILKT + ONRKS/COSP/COSS/CSKT - CCA services (cho ZFV0010)
 14. GLPCT (PCA) + CEPCT - Profit Center services (cho ZFV0011, ZFV0012)
 15. ANLA/ANLB/ANLC/ANLP/ANLV/ANLZ/ANLBZW/T087T/T093B/ANEK/ANEPV/TABWT/BSEG/BKPF - Asset services (cho ZFV0007, ZFV0015)
=============================================================================
"""
from __future__ import annotations

from abc import ABC, abstractmethod
from calendar import monthrange
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from io import BytesIO
from typing import Any, Generic, Iterator, TypeVar

from django.template.loader import render_to_string

# Re-export SAPClient để reports không cần import trực tiếp từ sap_client.
# Cho phép `from reports.core import SAPClient` thay vì `from reports.sap_client import SAPClient`.
from reports.sap_client import SAPClient  # noqa: F401


# =============================================================================
# 1. EXCEPTIONS
# =============================================================================

class SAPReportError(Exception):
    pass


class ValidationError(SAPReportError):
    def __init__(self, field: str, message: str = "Giá trị không hợp lệ"):
        self.field = field
        self.message = message
        super().__init__(f"[{field}] {message}")


class AuthorityCheckError(SAPReportError):
    pass


class MasterDataNotFoundError(SAPReportError):
    pass


class FinancialStatementVersionError(SAPReportError):
    pass


class SAPConnectionError(SAPReportError):
    pass


# =============================================================================
# 2. FISCAL CALENDAR
# =============================================================================

@dataclass(frozen=True)
class FiscalPeriod:
    fiscal_year: int
    fiscal_period: int
    calendar_year: int
    calendar_month: int

    @property
    def last_day(self) -> date:
        _, last = monthrange(self.calendar_year, self.calendar_month)
        return date(self.calendar_year, self.calendar_month, last)

    @property
    def first_day(self) -> date:
        return date(self.calendar_year, self.calendar_month, 1)

    def __str__(self):
        return f"FY{self.fiscal_year}/P{self.fiscal_period:02d}"


class FiscalCalendar:
    fiscal_start_month: int = 1

    @classmethod
    def to_fiscal_period(cls, year: int, month: int) -> FiscalPeriod:
        if not 1 <= month <= 12:
            raise ValueError(f"Month phải từ 1-12, nhận: {month}")

        if month >= cls.fiscal_start_month:
            fy = year
            period = month - cls.fiscal_start_month + 1
        else:
            fy = year - 1
            period = month - cls.fiscal_start_month + 13

        return FiscalPeriod(
            fiscal_year=fy,
            fiscal_period=period,
            calendar_year=year,
            calendar_month=month,
        )


class JapaneseFiscalCalendar(FiscalCalendar):
    """Năm tài chính Nhật: tháng 4 → tháng 3 năm sau."""
    fiscal_start_month = 4


# =============================================================================
# 3. COMPANY INFO
# =============================================================================

@dataclass(frozen=True)
class CompanyInfo:
    bukrs: str
    waers: str
    name: str


class CompanyInfoService:
    @classmethod
    def get(cls, sap_client, bukrs: str) -> CompanyInfo:
        from reports.sap_client import get_company_info
        
        info = get_company_info(sap_client, bukrs)
        if not info:
            raise MasterDataNotFoundError(f"Company Code không tồn tại: {bukrs}")
        
        return CompanyInfo(
            bukrs=info['bukrs'],
            waers=info['waers'],
            name=info['name'],
        )


# =============================================================================
# 4. GLT0 AGGREGATOR (qua SAP RFC)
# =============================================================================

@dataclass(frozen=True)
class AccountBalance:
    """Tương đương cặp (WKL-AMOUNTA, WKL-AMOUNTB) trong ABAP - Balance Sheet."""
    account: str
    beginning_balance: Decimal
    closing_balance: Decimal


@dataclass(frozen=True)
class PLAmounts:
    """
    P&L amounts cho 1 account (tương đương WKL-AMOUNTA/B/C trong ZRFV0002).
    """
    account: str
    amount_a: Decimal
    amount_b: Decimal
    amount_c: Decimal


@dataclass(frozen=True)
class GLT0QueryParams:
    """Params query GLT0."""
    bukrs: str
    fiscal_year: int
    rldnr: str = '00'
    rrcty: str = '0'
    rvers: str = '001'
    rpmax: str = '016'
    business_areas: list[str] | None = None
    currency: str = ''


class GLT0Aggregator:
    """Service load + aggregate GLT0 data từ SAP RFC."""

    def __init__(self, params: GLT0QueryParams, through_period: int):
        if not 1 <= through_period <= 16:
            raise ValueError(f"through_period phải từ 1-16, nhận: {through_period}")
        self.params = params
        self.through_period = through_period
        self._cache: dict[str, list[dict]] = {}
        self._loaded = False

    def load(self, sap_client):
        from reports.sap_client import query_glt0
        
        rows = query_glt0(
            sap=sap_client,
            bukrs=self.params.bukrs,
            fiscal_year=self.params.fiscal_year,
            rldnr=self.params.rldnr,
            rrcty=self.params.rrcty,
            rvers=self.params.rvers,
            rpmax=self.params.rpmax,
            business_areas=self.params.business_areas,
            currency=getattr(self.params, 'currency', '') or '',
        )
        
        cache: dict[str, list[dict]] = defaultdict(list)
        for row in rows:
            cache[row['RACCT']].append(row)
        
        self._cache = dict(cache)
        self._loaded = True

    def get_balance(self, account: str) -> AccountBalance:
        if not self._loaded:
            raise RuntimeError("Cần gọi load(sap_client) trước")
        
        records = self._cache.get(account, [])
        beginning = Decimal('0')
        closing = Decimal('0')
        
        for rec in records:
            hslvt = rec.get('HSLVT', Decimal('0'))
            beginning += hslvt
            
            period_sum = Decimal('0')
            for p in range(1, self.through_period + 1):
                period_sum += rec.get(f'HSL{p:02d}', Decimal('0'))
            
            closing += hslvt + period_sum
        
        return AccountBalance(
            account=account,
            beginning_balance=beginning,
            closing_balance=closing,
        )
    
    def list_accounts_in_range(
        self,
        account_from: str,
        account_to: str | None = None,
    ) -> list[str]:
        if not self._loaded:
            raise RuntimeError("Cần gọi load(sap_client) trước")
        
        if account_to is None or account_to == account_from:
            return [account_from] if account_from in self._cache else []
        
        result = [
            acct for acct in self._cache.keys()
            if account_from <= acct <= account_to
        ]
        result.sort()
        return result

    def get_balance_for_range(self, account_from: str, account_to: str | None = None):
        if account_to is None:
            return self.get_balance(account_from)
        
        if not self._loaded:
            raise RuntimeError("Cần gọi load(sap_client) trước")
        
        beginning = Decimal('0')
        closing = Decimal('0')
        
        for acct, records in self._cache.items():
            if account_from <= acct <= account_to:
                for rec in records:
                    hslvt = rec.get('HSLVT', Decimal('0'))
                    beginning += hslvt
                    
                    period_sum = Decimal('0')
                    for p in range(1, self.through_period + 1):
                        period_sum += rec.get(f'HSL{p:02d}', Decimal('0'))
                    
                    closing += hslvt + period_sum
        
        return AccountBalance(
            account=f"{account_from}-{account_to}",
            beginning_balance=beginning,
            closing_balance=closing,
        )

    def get_pl_amounts(self, account: str, mode: str, monat: int) -> PLAmounts:
        if not self._loaded:
            raise RuntimeError("Cần gọi load(sap_client) trước")
        
        records = self._cache.get(account, [])
        return self._aggregate_pl_records(records, mode, monat, 'HSL')

    def get_pl_amounts_for_range(
        self, account_from: str, account_to: str, mode: str, monat: int,
    ) -> PLAmounts:
        if not self._loaded:
            raise RuntimeError("Cần gọi load(sap_client) trước")
        
        all_records = []
        for acct, records in self._cache.items():
            if account_from <= acct <= account_to:
                all_records.extend(records)
        
        result = self._aggregate_pl_records(all_records, mode, monat, 'HSL')
        return PLAmounts(
            account=f"{account_from}-{account_to}",
            amount_a=result.amount_a,
            amount_b=result.amount_b,
            amount_c=result.amount_c,
        )

    @staticmethod
    def _aggregate_pl_records(records, mode, monat, prefix) -> PLAmounts:
        amount_a = Decimal('0')
        amount_b = Decimal('0')
        amount_c = Decimal('0')
        
        if mode == 'M':
            for rec in records:
                rec_a = Decimal('0')
                rec_b = Decimal('0')
                
                for idx in range(1, monat + 1):
                    if monat >= 7 and idx < 7:
                        continue
                    
                    val = rec.get(f'{prefix}{idx:02d}', Decimal('0'))
                    rec_a = val
                    rec_b += val
                
                amount_a += rec_a
                amount_b += rec_b
        
        else:
            for rec in records:
                rec_a = Decimal('0')
                rec_b = Decimal('0')
                rec_c = Decimal('0')
                
                for idx in range(1, 13):
                    val = rec.get(f'{prefix}{idx:02d}', Decimal('0'))
                    
                    if 1 <= idx <= 6:
                        rec_c += val
                    if 7 <= idx <= 12:
                        rec_a += val
                    rec_b += val
                
                amount_a += rec_a
                amount_b += rec_b
                amount_c += rec_c
        
        return PLAmounts(
            account='',
            amount_a=amount_a,
            amount_b=amount_b,
            amount_c=amount_c,
        )


# =============================================================================
# 5. GLPCT AGGREGATOR
# =============================================================================

@dataclass(frozen=True)
class GLPCTQueryParams:
    bukrs: str
    fiscal_year: int
    profit_centers: list[str]
    rldnr: str = '8A'
    rrcty: str = '0'
    rvers: str = '000'
    stagr: str = 'A000'


class GLPCTAggregator:
    """Service load + aggregate GLPCT data."""

    def __init__(self, params: GLPCTQueryParams):
        self.params = params
        self._records: list[dict] = []
        self._loaded = False

    # Fields cần lấy từ GLPCT cho P&L (key + MSL01..MSL12)
    GLPCT_KEY_FIELDS = [
        'RLDNR', 'RRCTY', 'RVERS', 'RYEAR',
        'RPRCTR', 'RBUKRS', 'KOKRS', 'RACCT', 'STAGR',
    ]
    GLPCT_AMOUNT_FIELDS = [f'MSL{i:02d}' for i in range(1, 13)]
    GLPCT_FIELDS = GLPCT_KEY_FIELDS + GLPCT_AMOUNT_FIELDS

    def load(self, sap_client):
        from reports.sap_client import query_glpct, _parse_decimal
        
        if not self.params.profit_centers:
            self._records = []
            self._loaded = True
            return
        
        # Note V010: KOKRS = BUKRS = V010 nên truyền bukrs vào kokrs filter
        raw_rows = query_glpct(
            sap_client,
            fields=self.GLPCT_FIELDS,
            rldnr=self.params.rldnr,
            rrcty=self.params.rrcty,
            rvers=self.params.rvers,
            ryear=str(self.params.fiscal_year),
            kokrs=self.params.bukrs,
            prctr_list=self.params.profit_centers,
            stagr=self.params.stagr,
        )
        
        # Filter Python-side: RACCT blank (totals row) + RBUKRS matches
        bukrs = self.params.bukrs
        filtered = [
            r for r in raw_rows
            if not r.get('RACCT', '').strip()
            and r.get('RBUKRS', '').strip() == bukrs
        ]
        
        # Parse MSL01..MSL12 → Decimal
        for row in filtered:
            for f in self.GLPCT_AMOUNT_FIELDS:
                row[f] = _parse_decimal(row.get(f, ''))
        
        self._records = filtered
        self._loaded = True

    def get_pl_amounts(self, mode: str, monat: int) -> PLAmounts:
        if not self._loaded:
            raise RuntimeError("Cần gọi load(sap_client) trước")
        
        records = [r for r in self._records if r.get('RBUKRS') == self.params.bukrs]
        return GLT0Aggregator._aggregate_pl_records(records, mode, monat, 'MSL')


# =============================================================================
# 6. CEPC SERVICE
# =============================================================================

class CEPCService:
    @classmethod
    def list_profit_centers(cls, sap_client, kokrs: str) -> list[str]:
        from reports.sap_client import query_cepc
        
        rows = query_cepc(sap_client, kokrs=kokrs)
        # Sort theo (KOKRS, PRCTR, DATBI) rồi dedup theo (KOKRS, PRCTR)
        # → giữ lại record latest DATBI cho mỗi PC
        rows.sort(key=lambda r: (r.get('KOKRS', ''), r.get('PRCTR', ''), r.get('DATBI', '')))
        
        seen = set()
        result = []
        for row in rows:
            prctr = row.get('PRCTR', '').strip()
            if prctr and prctr not in seen:
                seen.add(prctr)
                result.append(prctr)
        
        return result


# =============================================================================
# 7. FS VERSION
# =============================================================================

NODE_TYPE_ROOT = 'R'
NODE_TYPE_POSITION = 'P'
NODE_TYPE_ACCOUNT_INTERVAL = 'A'
NODE_TYPE_GL_ACCOUNT = 'G'

PAGE_ASSETS = 1
PAGE_LIAB_EQUITY = 2
PAGE_PL = 3


@dataclass
class FSNodeInfo:
    group: str = ''
    text: str = ''
    racct: str = ''
    racct_to: str = ''
    node_type: str = ''
    page_index: int = 0
    index: int = 0
    tlevel: int = 0
    pos_id: int | None = None
    is_summable: bool = True


@dataclass
class FSVersionTree:
    versn: str
    nodes: list[FSNodeInfo] = field(default_factory=list)

    def __iter__(self) -> Iterator[FSNodeInfo]:
        return iter(self.nodes)

    def __len__(self):
        return len(self.nodes)

    def reverse_iter(self) -> Iterator[FSNodeInfo]:
        return reversed(self.nodes)

    def find_by_group(self, group_key: str) -> FSNodeInfo | None:
        return next((n for n in self.nodes if n.group == group_key), None)


class FSVersionService:
    ASSETS_CONTAINER_PATTERN = '0'
    LIAB_CONTAINER_PATTERN = '2'
    PL_CONTAINER_PATTERN = '4'

    def __init__(self, versn: str):
        self.versn = versn

    def load_tree(self, sap_client) -> FSVersionTree:
        from reports.sap_client import get_fs_version_tree

        tree = FSVersionTree(versn=self.versn)

        try:
            raw_nodes = get_fs_version_tree(sap_client, self.versn)
        except ValueError as e:
            raise FinancialStatementVersionError(str(e))

        if not raw_nodes:
            raise FinancialStatementVersionError(
                f"FS Version '{self.versn}' không có data"
            )

        nodes_by_id = {n['node_id']: n for n in raw_nodes}
        expanded_nodes = self._expand_nodes(raw_nodes, nodes_by_id)
        page_index_by_node_id = self._assign_page_index(raw_nodes, nodes_by_id)

        sequence = 0
        for raw in expanded_nodes:
            sequence += 1
            node_info = self._to_fs_node_info(
                raw=raw,
                sequence=sequence,
                page_index=page_index_by_node_id.get(
                    raw.get('_parent_node_id', raw['node_id']), 0
                ),
            )
            tree.nodes.append(node_info)

        return tree

    def _expand_nodes(self, raw_nodes, nodes_by_id):
        expanded = []
        for node in raw_nodes:
            expanded.append(node)
            
            intervals = node.get('account_intervals', [])
            for iv in intervals:
                virtual_node = {
                    'node_id': node['node_id'] * 1000 + len(expanded),
                    'parent_id': node['node_id'],
                    '_parent_node_id': node['node_id'],
                    'tlevel': node['tlevel'] + 1,
                    'node_type': 'A',
                    'ergsl': '',
                    'text': '',
                    'is_summable': True,
                    'sign_flip': node.get('sign_flip', False),
                    'account_from': iv['from'],
                    'account_to': iv['to'],
                    'account_intervals': [],
                }
                expanded.append(virtual_node)
        
        return expanded

    def _assign_page_index(self, raw_nodes, nodes_by_id):
        page_index_by_id = {}
        
        level2_containers = [n for n in raw_nodes if n['tlevel'] == 2]
        
        for container in level2_containers:
            ergsl = container.get('ergsl', '').strip()
            if not ergsl:
                continue
            
            first_char = ergsl[0]
            if first_char == self.ASSETS_CONTAINER_PATTERN:
                self._mark_subtree(container['node_id'], 1, nodes_by_id, page_index_by_id)
            elif first_char == self.LIAB_CONTAINER_PATTERN:
                self._mark_subtree(container['node_id'], 2, nodes_by_id, page_index_by_id)
            elif first_char == self.PL_CONTAINER_PATTERN:
                self._mark_subtree(container['node_id'], 3, nodes_by_id, page_index_by_id)
        
        return page_index_by_id

    def _mark_subtree(self, root_id, page_index, nodes_by_id, result):
        result[root_id] = page_index
        for node_id, node in nodes_by_id.items():
            if node.get('parent_id') == root_id:
                self._mark_subtree(node_id, page_index, nodes_by_id, result)

    def _to_fs_node_info(self, raw, sequence, page_index):
        node_type = raw.get('node_type', '').strip()
        is_summable = raw.get('is_summable', True)
        
        if node_type == 'A' and raw.get('account_from'):
            return FSNodeInfo(
                racct=raw['account_from'],
                racct_to=raw.get('account_to', '') or '',
                node_type=NODE_TYPE_ACCOUNT_INTERVAL,
                page_index=page_index,
                index=sequence,
                tlevel=raw['tlevel'],
                is_summable=is_summable,
            )
        elif not node_type or node_type == 'P':
            return FSNodeInfo(
                group=raw['ergsl'],
                text=raw.get('text', '') or raw['ergsl'],
                node_type=NODE_TYPE_POSITION,
                page_index=page_index,
                index=sequence,
                tlevel=raw['tlevel'],
                pos_id=raw['node_id'],
                is_summable=is_summable,
            )
        else:
            return FSNodeInfo(
                group=raw['ergsl'],
                text=raw.get('text', '') or raw['ergsl'],
                node_type=NODE_TYPE_ROOT if node_type == 'R' else NODE_TYPE_POSITION,
                page_index=page_index,
                index=sequence,
                tlevel=raw['tlevel'],
                is_summable=is_summable,
            )


# =============================================================================
# 8. BASE REPORT
# =============================================================================

TParams = TypeVar('TParams')
TData = TypeVar('TData')


@dataclass
class ReportContext(Generic[TParams, TData]):
    params: TParams
    data: TData | None = None
    metadata: dict = field(default_factory=dict)


class Renderer(ABC, Generic[TData]):
    content_type: str = ''
    file_extension: str = ''

    @abstractmethod
    def render(self, context: ReportContext) -> bytes | str:
        ...


class BaseReport(ABC, Generic[TParams, TData]):
    name: str = ''
    program_id: str = ''

    def __init__(self, params: TParams, renderer: Renderer):
        self.params = params
        self.renderer = renderer
        self.context: ReportContext[TParams, TData] = ReportContext(params=params)

    def execute(self) -> bytes | str:
        self.validate()
        self.context.data = self.process_data(self.fetch_data())
        return self.renderer.render(self.context)

    @abstractmethod
    def validate(self) -> None:
        ...

    @abstractmethod
    def fetch_data(self) -> Any:
        ...

    @abstractmethod
    def process_data(self, raw_data: Any) -> TData:
        ...


# =============================================================================
# 9. RENDERERS
# =============================================================================

class HTMLRenderer(Renderer):
    content_type = 'text/html; charset=utf-8'
    file_extension = 'html'

    def __init__(self, template_name: str):
        self.template_name = template_name

    def render(self, context: ReportContext) -> str:
        return render_to_string(
            template_name=self.template_name,
            context={
                'data': context.data,
                'params': context.params,
                'meta': context.metadata,
            },
        )


class PDFRenderer(Renderer):
    content_type = 'application/pdf'
    file_extension = 'pdf'

    DEFAULT_PATHS = [
        r'C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe',
        r'C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe',
        '/usr/bin/wkhtmltopdf',
        '/usr/local/bin/wkhtmltopdf',
    ]

    def __init__(
        self,
        template_name: str,
        base_url: str | None = None,
        orientation: str = 'Landscape',
    ):
        self.html_renderer = HTMLRenderer(template_name)
        self.base_url = base_url
        self.orientation = orientation

    def render(self, context: ReportContext) -> bytes:
        try:
            import pdfkit
        except ImportError as e:
            raise ImportError(
                "PDFRenderer cần pdfkit. Cài: pip install pdfkit"
            ) from e

        html_str = self.html_renderer.render(context)

        wk_path = self._find_wkhtmltopdf()
        if not wk_path:
            raise RuntimeError(
                "Không tìm thấy wkhtmltopdf.exe. Vui lòng:\n"
                "1. Download và cài đặt từ: https://wkhtmltopdf.org/downloads.html\n"
                "2. Hoặc set WKHTMLTOPDF_PATH trong settings.py"
            )

        config = pdfkit.configuration(wkhtmltopdf=wk_path)

        options = {
            'orientation': self.orientation,
            'page-size': 'A4',
            'margin-top': '5mm',
            'margin-bottom': '5mm',
            'margin-left': '5mm',
            'margin-right': '5mm',
            'encoding': 'UTF-8',
            'enable-local-file-access': None,
            'print-media-type': None,
            'disable-smart-shrinking': None,
            'dpi': '96',
            'image-quality': '100',
            'quiet': '',
        }

        try:
            pdf_bytes = pdfkit.from_string(
                html_str,
                False,
                configuration=config,
                options=options,
            )
            return pdf_bytes
        except Exception as e:
            raise RuntimeError(
                f"wkhtmltopdf render failed: {e}"
            ) from e

    def _find_wkhtmltopdf(self) -> str | None:
        import os
        from django.conf import settings

        custom_path = getattr(settings, 'WKHTMLTOPDF_PATH', None)
        if custom_path and os.path.isfile(custom_path):
            return custom_path

        for path in self.DEFAULT_PATHS:
            if os.path.isfile(path):
                return path

        import shutil
        return shutil.which('wkhtmltopdf')


class ExcelRendererBase(Renderer):
    content_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    file_extension = 'xlsx'

    def render(self, context: ReportContext) -> bytes:
        try:
            from openpyxl import Workbook
        except ImportError as e:
            raise ImportError(
                "ExcelRenderer cần openpyxl. Cài: pip install openpyxl"
            ) from e

        wb = Workbook()
        wb.remove(wb.active)
        self.write_workbook(wb, context)

        buffer = BytesIO()
        wb.save(buffer)
        return buffer.getvalue()

    @abstractmethod
    def write_workbook(self, workbook, context: ReportContext) -> None:
        ...


# =============================================================================
# 10. T011 + SKAT SERVICES (cho ZFV0003)
# =============================================================================

@dataclass(frozen=True)
class GLAccountText:
    saknr: str
    txt50: str


class T011Service:
    @classmethod
    def get_chart_of_accounts(cls, sap_client, versn: str) -> str:
        from reports.sap_client import get_fs_version_info
        
        info = get_fs_version_info(sap_client, versn)
        if not info:
            return ''
        return info.get('ktopl', '')


class SKATService:
    @classmethod
    def get_account_texts(
        cls,
        sap_client,
        ktopl: str,
        accounts: list[str],
        spras: str = 'E',
    ) -> dict[str, str]:
        from reports.sap_client import query_skat
        
        if not accounts or not ktopl:
            return {}
        
        accounts = list(set(accounts))
        
        rows = query_skat(
            sap_client,
            ktopl=ktopl,
            saknr_list=accounts,
            spras=spras,
        )
        
        result = {}
        for row in rows:
            saknr = row.get('SAKNR', '').strip()
            txt50 = row.get('TXT50', '').strip()
            if saknr and txt50:
                result[saknr] = txt50
        
        return result
    
    @classmethod
    def get_accounts_in_ranges(
        cls,
        sap_client,
        ktopl: str,
        ranges: list[tuple[str, str]],
        spras: str = 'E',
    ) -> dict[str, str]:
        from reports.sap_client import get_skat_accounts_in_ranges
        
        if not ranges or not ktopl:
            return {}
        
        return get_skat_accounts_in_ranges(
            sap_client,
            ktopl,
            ranges,
            spras=spras,
        )


# =============================================================================
# 11. BKPF/BSEG/T003T/PARTNER NAME SERVICES (cho ZFV0004)
# =============================================================================

@dataclass(frozen=True)
class DocumentItemData:
    buzei: int
    sgtxt: str
    hkont: str
    txt50: str
    name1: str
    kostl: str
    shkzg: str
    wrbtr: Decimal
    dmbtr: Decimal
    
    @property
    def amount_debit(self) -> Decimal:
        return self.dmbtr if self.shkzg == 'S' else Decimal('0')
    
    @property
    def amount_credit(self) -> Decimal:
        return self.dmbtr if self.shkzg == 'H' else Decimal('0')
    
    @property
    def signed_wrbtr(self) -> Decimal:
        return -self.wrbtr if self.shkzg == 'H' else self.wrbtr


@dataclass
class DocumentHeaderData:
    blart: str
    bldat: date | None
    budat: date | None
    belnr: str
    usnam: str
    waers: str
    kursf: Decimal
    bltxt: str
    items: list[DocumentItemData] = field(default_factory=list)
    kursf_show_slash: bool = False
    
    @property
    def total_wrbtr(self) -> Decimal:
        return sum(
            (it.wrbtr for it in self.items if it.shkzg == 'S'),
            Decimal('0'),
        )
    
    @property
    def total_debit(self) -> Decimal:
        return sum((it.amount_debit for it in self.items), Decimal('0'))
    
    @property
    def total_credit(self) -> Decimal:
        return sum((it.amount_credit for it in self.items), Decimal('0'))


class T003TService:
    @classmethod
    def get_doctype_texts(cls, sap_client, spras: str = 'E') -> dict[str, str]:
        from reports.sap_client import query_t003t
        
        rows = query_t003t(sap_client, spras=spras)
        result = {}
        for r in rows:
            blart = r.get('BLART', '').strip()
            ltext = r.get('LTEXT', '').strip()
            if blart and ltext:
                result[blart] = ltext
        return result


class PartnerNameService:
    """Service lookup NAME1 cho Customer / Vendor / Asset."""
    
    @classmethod
    def get_customer_names(cls, sap_client, kunnr_list: list[str]) -> dict[str, str]:
        from reports.sap_client import query_kna1
        
        if not kunnr_list:
            return {}
        
        kna1_rows = query_kna1(sap_client, kunnr_list)
        if not kna1_rows:
            return {}
        
        kunnr_to_adrnr = {}
        adrnr_list = []
        for r in kna1_rows:
            kunnr = r.get('KUNNR', '').strip()
            adrnr = r.get('ADRNR', '').strip()
            if kunnr and adrnr:
                kunnr_to_adrnr[kunnr] = adrnr
                adrnr_list.append(adrnr)
        
        if not adrnr_list:
            return {}
        
        adrc_names = cls._get_adrc_names(sap_client, list(set(adrnr_list)))
        
        result = {}
        for kunnr, adrnr in kunnr_to_adrnr.items():
            if adrnr in adrc_names:
                result[kunnr] = adrc_names[adrnr]
        return result
    
    @classmethod
    def get_vendor_names(cls, sap_client, lifnr_list: list[str]) -> dict[str, str]:
        """
        LFA1 → ADRNR → ADRC → NAME1.
        
        Đơn giản hóa: dùng helper Part D `get_vendor_names()` đã làm sẵn join logic.
        """
        # Import với alias để tránh đụng tên với method này
        from reports.sap_client import get_vendor_names as sap_get_vendor_names
        
        if not lifnr_list:
            return {}
        
        return sap_get_vendor_names(sap_client, lifnr_list)
    
    @classmethod
    def get_asset_names(
        cls, sap_client, bukrs: str, asset_keys: list[tuple[str, str]]
    ) -> dict[tuple[str, str], str]:
        from reports.sap_client import get_asset_master_names
        
        if not asset_keys:
            return {}
        return get_asset_master_names(sap_client, bukrs, asset_keys)
    
    @classmethod
    def _get_adrc_names(cls, sap_client, adrnr_list: list[str]) -> dict[str, str]:
        """
        Lấy NAME1 từ ADRC cho list addresses.
        
        Đơn giản hóa: dùng query_adrc() Part C đã batch sẵn.
        """
        from reports.sap_client import query_adrc
        
        if not adrnr_list:
            return {}
        
        all_rows = query_adrc(sap_client, adrnr_list)
        
        # Sort by DATE_FROM desc → pick latest valid per ADDRNUMBER
        all_rows.sort(
            key=lambda r: (r.get('ADDRNUMBER', ''), r.get('DATE_FROM', '')),
            reverse=True,
        )
        
        result = {}
        for r in all_rows:
            adrnr = r.get('ADDRNUMBER', '').strip()
            name1 = r.get('NAME1', '').strip()
            if adrnr and name1 and adrnr not in result:
                result[adrnr] = name1
        
        return result


class BKPFService:
    @classmethod
    def get_documents(
        cls,
        sap_client,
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
    ) -> list[dict]:
        from reports.sap_client import query_bkpf_with_filters
        
        return query_bkpf_with_filters(
            sap_client,
            bukrs,
            gjahr,
            belnr_from=belnr_from, belnr_to=belnr_to,
            blart_from=blart_from, blart_to=blart_to,
            budat_from=budat_from, budat_to=budat_to,
            cpudt_from=cpudt_from, cpudt_to=cpudt_to,
            usnam_from=usnam_from, usnam_to=usnam_to,
        )


class BSEGService:
    @classmethod
    def get_items(
        cls,
        sap_client,
        bukrs: str,
        gjahr: int,
        belnr_list: list[str],
    ) -> list[dict]:
        from reports.sap_client import query_bseg
        
        return query_bseg(
            sap_client,
            bukrs,
            str(gjahr),
            belnr_list=belnr_list,
        )


# =============================================================================
# 12. GLT0 (RAW), BSIS, SKB1 SERVICES (cho ZFV0005 - Bankroll Status)
# =============================================================================
#
# Cac service nay expose raw rows tu RFC voi conversion don gian (list -> dict).
# KHAC voi GLT0Aggregator: GLT0Aggregator cache + tinh AccountBalance,
# GLT0Service chi tra ve raw rows de caller iterate voi custom logic.

class GLT0Service:
    """
    Direct GLT0 query - tra ve raw rows (Decimal-parsed).
    
    Dung cho report can iterate GLT0 voi custom logic (pattern matching,
    period range sum tu month begin, ...). Cac report can balance aggregation
    per-account thi dung GLT0Aggregator.
    
    Dung boi: ZFV0005 (Bankroll Status month-begin balance)
    """
    
    @staticmethod
    def get_rows(
        sap_client,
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
        Lay raw GLT0 rows. TSLVT/HSLVT/TSL01..16/HSL01..16 da duoc parse Decimal.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            fiscal_year: Fiscal year (int)
            rldnr: Ledger (default '00')
            rrcty: Record Type (default '0')
            rvers: Version (default '001')
            rpmax: Max period (default '016')
            business_areas: Filter business areas (optional)
            currency: Filter currency (optional)
        
        Returns:
            list[dict] voi cac fields chuan cua GLT0 (RACCT, RTCUR, RBUSA,
            HSLVT, TSLVT, HSL01..16, TSL01..16, ...).
        """
        from reports.sap_client import query_glt0
        return query_glt0(
            sap=sap_client,
            bukrs=bukrs,
            fiscal_year=fiscal_year,
            rldnr=rldnr,
            rrcty=rrcty,
            rvers=rvers,
            rpmax=rpmax,
            business_areas=business_areas,
            currency=currency,
        )


class BSISService:
    """
    BSIS (Accounting: Secondary Index for G/L Accounts) - open items.
    
    Dung boi: ZFV0005 (Bankroll Status transactions trong period)
    """
    
    @staticmethod
    def get_open_items(
        sap_client,
        bukrs_list: list[str],
        hkont_patterns: list[str] | None = None,
        budat_from: str | None = None,
        budat_to: str | None = None,
    ) -> list[dict]:
        """
        Lay BSIS open items theo filter.
        
        Args:
            sap_client: SAPClient instance
            bukrs_list: List Company Codes
            hkont_patterns: List HKONT patterns (SAP wildcard, vd '111%')
            budat_from: Posting date from (YYYYMMDD)
            budat_to: Posting date to (YYYYMMDD)
        
        Returns:
            list[dict] BSIS rows raw (caller tu filter range).
        """
        from reports.sap_client import query_bsis
        return query_bsis(
            sap=sap_client,
            bukrs_list=bukrs_list,
            hkont_patterns=hkont_patterns,
            budat_from=budat_from,
            budat_to=budat_to,
        )


class SKB1Service:
    """
    SKB1 (G/L Account at Company Code level) - account currency lookup.
    
    Dung boi: ZFV0005 (Bankroll Status account currency mapping)
    """
    
    @staticmethod
    def get_account_currencies(
        sap_client,
        bukrs: str,
        saknr_list: list[str],
    ) -> dict[str, str]:
        """
        Lay currency cua moi G/L account o muc Company Code.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            saknr_list: List G/L account numbers
        
        Returns:
            dict {SAKNR: WAERS}
        """
        if not saknr_list:
            return {}
        from reports.sap_client import query_skb1
        rows = query_skb1(sap_client, bukrs, saknr_list)
        result: dict[str, str] = {}
        for r in rows:
            saknr = (r.get('SAKNR', '') or '').strip()
            waers = (r.get('WAERS', '') or '').strip()
            if saknr:
                result[saknr] = waers
        return result


# =============================================================================
# 13. SKA1 BILKT + ONRKS/COSP/COSS/CSKT - CCA SERVICES (cho ZFV0010)
# =============================================================================
#
# Service nhom Cost Center Accounting:
#   - BilanzKontoService: convert G/L Account -> Group Account (Bilanz Konto)
#   - CostObjectService: Cost Object (ONRKS), Actual Costs (COSP/COSS),
#                        Cost Center Texts (CSKT)

class BilanzKontoService:
    """
    SKA1 (G/L Master) - Bilanz Konto (Group Account) mapping.
    
    Bilanz Konto la group account dung trong financial statement reporting.
    SAP map G/L account chi tiet (SAKNR) -> group account (BILKT) qua SKA1.
    
    Dung boi: ZFV0010 (CCA), ZFV0011 (PCA), ZFV0012 (PC Inc/Dec)
    """
    
    @staticmethod
    def get_bilkt_map(
        sap_client,
        ktopl: str,
        saknr_list: list[str],
    ) -> dict[str, str]:
        """
        Map G/L Account (SAKNR) -> Bilanz Konto (BILKT).
        
        Args:
            sap_client: SAPClient instance
            ktopl: Chart of Accounts
            saknr_list: List G/L account numbers
        
        Returns:
            dict {SAKNR: BILKT}. Neu account khong co BILKT thi key skip.
        """
        if not saknr_list:
            return {}
        from reports.sap_client import get_ska1_bilkt
        return get_ska1_bilkt(sap_client, ktopl, saknr_list)


class CostObjectService:
    """
    Cost Center Accounting (CCA) services:
      - ONRKS: Cost Object (OBJNR) -> Cost Center (KOSTL) mapping
      - COSP: External actual costs (postings tu FI)
      - COSS: Internal actual costs (allocations, settlements)
      - CSKT: Cost Center texts
    
    Dung boi: ZFV0010 (Expense Detail CCA)
    """
    
    @staticmethod
    def get_objnr_to_kostl(
        sap_client,
        kokrs: str,
        kostl_from: str = '',
        kostl_to: str = '',
    ) -> dict[str, str]:
        """
        Build map OBJNR -> KOSTL tu ONRKS.
        
        ONRKS la mapping table giua internal Cost Object Number (OBJNR) va
        Cost Center (KOSTL). Reports can join OBJNR (tu COSP/COSS) sang KOSTL
        de hien thi dung Cost Center.
        
        Args:
            sap_client: SAPClient instance
            kokrs: Controlling Area
            kostl_from: Cost Center filter from (optional)
            kostl_to: Cost Center filter to (optional)
        
        Returns:
            dict {OBJNR: KOSTL}
        """
        from reports.sap_client import query_onrks
        rows = query_onrks(
            sap=sap_client,
            kokrs=kokrs,
            kostl_from=kostl_from,
            kostl_to=kostl_to,
        )
        result: dict[str, str] = {}
        for r in rows:
            objnr = (r.get('OBJNR', '') or '').strip()
            kostl = (r.get('KOSTL', '') or '').strip()
            if objnr and kostl:
                result[objnr] = kostl
        return result
    
    @staticmethod
    def get_actual_costs_external(
        sap_client,
        objnr_list: list[str],
        gjahr: str,
        lednr: str = '00',
        wrttp: str = '04',
        versn: str = '000',
        vrgng: str = 'COIN',
    ) -> list[dict]:
        """
        Get COSP (External postings - actual costs from FI).
        
        VRGNG='COIN' la default cho External postings.
        WKG001..WKG012 (period amounts) da duoc parse Decimal.
        
        Args:
            sap_client: SAPClient instance
            objnr_list: List Cost Object Numbers
            gjahr: Fiscal year
            lednr/wrttp/versn/vrgng: Standard CO filter params
        
        Returns:
            list[dict] raw COSP rows (caller iterate de aggregate)
        """
        if not objnr_list:
            return []
        from reports.sap_client import query_cosp
        return query_cosp(
            sap=sap_client,
            objnr_list=objnr_list,
            gjahr=gjahr,
            lednr=lednr, wrttp=wrttp,
            versn=versn, vrgng=vrgng,
        )
    
    @staticmethod
    def get_actual_costs_internal(
        sap_client,
        objnr_list: list[str],
        gjahr: str,
        lednr: str = '00',
        wrttp: str = '04',
        versn: str = '000',
        vrgng: str = 'RKIV',
    ) -> list[dict]:
        """
        Get COSS (Internal postings - allocations/settlements).
        
        VRGNG='RKIV' la default cho Internal postings.
        WKG001..WKG012 (period amounts) da duoc parse Decimal.
        
        Args:
            sap_client: SAPClient instance
            objnr_list: List Cost Object Numbers
            gjahr: Fiscal year
            lednr/wrttp/versn/vrgng: Standard CO filter params
        
        Returns:
            list[dict] raw COSS rows
        """
        if not objnr_list:
            return []
        from reports.sap_client import query_coss
        return query_coss(
            sap=sap_client,
            objnr_list=objnr_list,
            gjahr=gjahr,
            lednr=lednr, wrttp=wrttp,
            versn=versn, vrgng=vrgng,
        )
    
    @staticmethod
    def get_cost_center_texts(
        sap_client,
        kokrs: str,
        kostl_list: list[str],
        datbi_min: str = '',
        spras: str = 'E',
    ) -> list[dict]:
        """
        Get CSKT (Cost Center Texts).
        
        CSKT co the co nhieu records cho 1 KOSTL (different DATBI validity).
        Tra ve raw rows; caller tu sort/dedup theo DATBI desc neu can lay latest.
        
        Args:
            sap_client: SAPClient instance
            kokrs: Controlling Area
            kostl_list: List Cost Centers
            datbi_min: Validity end date filter (YYYYMMDD)
            spras: Language (default 'E')
        
        Returns:
            list[dict] raw CSKT rows voi fields KOSTL, KTEXT, DATBI, ...
        """
        if not kostl_list:
            return []
        from reports.sap_client import query_cskt
        return query_cskt(
            sap=sap_client,
            kokrs=kokrs,
            kostl_list=kostl_list,
            datbi_min=datbi_min,
            spras=spras,
        )


# =============================================================================
# 14. GLPCT (PCA) + CEPCT - PROFIT CENTER SERVICES (cho ZFV0011, ZFV0012)
# =============================================================================
#
# Service nhom Profit Center Accounting (EC-PCA):
#   - GLPCT: Profit Center P&L Totals
#   - CEPCT: Profit Center Texts
#
# Batch 3 (ZFV0011): get_pca_summed, get_texts
# Batch 4 (ZFV0012) se mo rong them: get_full_summed, get_hierarchy, get_kokrs, ...

class ProfitCenterService:
    """
    EC-PCA (Profit Center Accounting) services.
    
    Methods cho ZFV0011 (PCA Expense Detail):
      - get_pca_summed: GLPCT PCA-summed (HSL only, theo period range)
      - get_texts: CEPCT raw rows (caller tu dedup theo DATBI)
    
    Methods cho ZFV0012 (PC Inc/Dec):
      - get_kokrs_for_bukrs: TKA02 lookup
      - get_hierarchy: Profit Center Group hierarchy (set tables)
      - get_full_summed: GLPCT full (HSL + MSL, voi STAGR bug fix)
      - get_centers_in_kokrs: CEPC master records cho KOKRS + validity period
    
    Dung boi: ZFV0011, ZFV0012
    """
    
    # -------------------------------------------------------------------------
    # ZFV0011 methods (Batch 3)
    # -------------------------------------------------------------------------
    
    @staticmethod
    def get_pca_summed(
        sap_client,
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
        hoart_from: str = '',
        hoart_to: str = '',
    ) -> list[dict]:
        """
        GLPCT PCA-summed: load GLPCT + sum HSL01..HSL[period] in range.
        
        Filter RHOART range (cost element category) Python-side.
        Returns aggregated records voi RPRCTR, RACCT, RHOART, AMOUNT (Decimal).
        
        Args:
            sap_client: SAPClient instance
            kokrs: Controlling Area
            gjahr: Fiscal year
            monat_from/monat_to: Period range (1-16, will sum HSL{period:02d})
            prctr_from/prctr_to: Profit Center range filter
            rldnr/rrcty/rvers/rpmax: Standard GLPCT ledger params
            hoart_from/hoart_to: RHOART (cost element category) range filter
        
        Returns:
            list[dict] voi keys RPRCTR, RACCT, RHOART, AMOUNT
        """
        from reports.sap_client import get_glpct_pca_summed
        return get_glpct_pca_summed(
            sap=sap_client,
            kokrs=kokrs,
            gjahr=gjahr,
            monat_from=monat_from,
            monat_to=monat_to,
            prctr_from=prctr_from,
            prctr_to=prctr_to,
            rldnr=rldnr,
            rrcty=rrcty,
            rvers=rvers,
            rpmax=rpmax,
            hoart_from=hoart_from,
            hoart_to=hoart_to,
        )
    
    @staticmethod
    def get_texts(
        sap_client,
        kokrs: str,
        prctr_list: list[str],
        datbi_min: str = '',
        spras: str = 'E',
    ) -> list[dict]:
        """
        Get CEPCT (Profit Center Texts).
        
        CEPCT co the co nhieu records cho 1 PRCTR (different DATBI validity).
        Tra ve raw rows; caller tu sort/dedup theo DATBI desc neu can lay latest.
        
        Args:
            sap_client: SAPClient instance
            kokrs: Controlling Area
            prctr_list: List Profit Centers
            datbi_min: Validity end date filter (YYYYMMDD)
            spras: Language (default 'E')
        
        Returns:
            list[dict] raw CEPCT rows voi fields PRCTR, KTEXT, DATBI, ...
        """
        if not prctr_list:
            return []
        from reports.sap_client import query_cepct
        return query_cepct(
            sap=sap_client,
            kokrs=kokrs,
            prctr_list=prctr_list,
            datbi_min=datbi_min,
            spras=spras,
        )
    
    # -------------------------------------------------------------------------
    # ZFV0012 methods (Batch 4)
    # -------------------------------------------------------------------------
    
    @staticmethod
    def get_kokrs_for_bukrs(sap_client, bukrs: str) -> str:
        """
        Lookup KOKRS (Controlling Area) cho 1 BUKRS qua TKA02.
        
        V010 specific: KOKRS = BUKRS = 'V010' nhung function nay van check
        de support multi-company scenario.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
        
        Returns:
            KOKRS string (rong neu khong tim thay)
        """
        from reports.sap_client import get_tka02_kokrs
        return get_tka02_kokrs(sap_client, bukrs)
    
    @staticmethod
    def get_hierarchy(
        sap_client,
        kokrs: str,
        setname: str,
        setclass: str,
        spras: str = 'E',
    ) -> dict:
        """
        Load Profit Center Group hierarchy tu set tables (SETHEADERT/SETNODE/SETLEAF).
        
        Hierarchy duoc dung de duyet cay PC groups (vd PCV -> child groups -> leaf PCs).
        
        Args:
            sap_client: SAPClient instance
            kokrs: Controlling Area (la SUBCLASS trong set tables)
            setname: Top set name (vd 'PCV')
            setclass: Set class (vd '0106' cho PC Group)
            spras: Language (default 'E')
        
        Returns:
            dict {
                'descriptions': {SETNAME: SETTEXT},
                'children': {parent_setname: [child_setname, ...]},
                'leaves': {parent_setname: [leaf_value, ...]},
            }
        """
        from reports.sap_client import load_profit_center_hierarchy
        return load_profit_center_hierarchy(
            sap=sap_client,
            kokrs=kokrs,
            setname=setname,
            setclass=setclass,
            spras=spras,
        )
    
    @staticmethod
    def get_full_summed(
        sap_client,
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
        GLPCT full-summed: load GLPCT voi CA HSL lan MSL fields.
        
        Khac voi get_pca_summed (HSL only): function nay load ca HSL (accounting
        amount) lan MSL (production quantity). ZFV0012 can ca 2:
          - STAGR='A000': MSL chua production quantity (row Production Amount)
          - STAGR='' or khac: HSL chua accounting amount (cac row Account Group)
        
        IMPORTANT: Da fix bug STAGR filter. Tham so `stagr` o day la marker code
        de caller phan biet records sau khi load (KHONG dung lam SAP WHERE filter).
        Internally, query_glpct se load TAT CA STAGR; caller distinguish theo
        STAGR field trong return data.
        
        Args:
            sap_client: SAPClient instance
            kokrs: Controlling Area
            bukrs: Company Code
            gjahr: Fiscal year
            monat_from/monat_to: Period range (1-16)
            rldnr/rrcty/rvers: Ledger params
            stagr: Production STAGR marker (default 'A000')
        
        Returns:
            list[dict] voi keys RBUKRS, RPRCTR, KOKRS, RACCT, STAGR,
            AMOUNT_HSL (Decimal), AMOUNT_MSL (Decimal)
        """
        from reports.sap_client import get_glpct_full_summed
        return get_glpct_full_summed(
            sap=sap_client,
            kokrs=kokrs,
            bukrs=bukrs,
            gjahr=gjahr,
            monat_from=monat_from,
            monat_to=monat_to,
            rldnr=rldnr,
            rrcty=rrcty,
            rvers=rvers,
            stagr=stagr,
        )
    
    @staticmethod
    def get_centers_in_kokrs(
        sap_client,
        kokrs: str,
        valid_from: str,
        valid_to: str,
    ) -> list[dict]:
        """
        Load tat ca CEPC (Profit Center master) records trong KOKRS valid trong period.
        
        Dung de discover all PCs co data trong validity range (vd: 1 fiscal year),
        bao gom ca cac PC chua xuat hien trong GLPCT (legacy/inactive PCs).
        
        Args:
            sap_client: SAPClient instance
            kokrs: Controlling Area
            valid_from: Validity start (YYYYMMDD)
            valid_to: Validity end (YYYYMMDD)
        
        Returns:
            list[dict] CEPC rows voi PRCTR, DATAB, DATBI, ...
        """
        from reports.sap_client import get_cepc_for_groups
        return get_cepc_for_groups(
            sap=sap_client,
            kokrs=kokrs,
            valid_from=valid_from,
            valid_to=valid_to,
        )


# =============================================================================
# 15. ASSET SERVICES (cho ZFV0007 - Fixed Asset Dep, ZFV0015 - Asset Proof)
# =============================================================================
#
# Service nhom Asset Accounting (FI-AA):
#   - AssetMasterService: Master data (ANLA, ANLB, ANLV, ANLZ, T093B, vendor names)
#   - AssetTransactionService: Transactional data (ANLC, ANLP, ANLBZW)
#   - EvalGroupTextService: T087T eval group texts
#
# Cac service nay encapsulate:
#   - probe_optional logic (V010 missing fields trong ANLA)
#   - latest BDATU filtering (ANLV, ANLB, ANLZ)
#   - dict conversion (list -> keyed dict)
#   - BZWPRZ integer recovery (ANLBZW - V010 RFC truncation workaround)

class AssetMasterService:
    """
    Asset Master Data services - read-only master tables.
    
    Methods:
      - get_currencies: T093B currency per dep area
      - get_assets: ANLA master records (with probe_optional cho V010)
      - get_depreciation_terms: ANLB latest BDATU per (ANLN1, ANLN2, AFABE)
      - get_insurance: ANLV latest BDATU per (ANLN1, ANLN2)
      - get_time_dep_allocation: ANLZ latest per (ANLN1, ANLN2) - Cost Center, Location, Room
      - get_vendor_names: LFA1 + ADRC join cho vendor names
    
    Dung boi: ZFV0007 (Fixed Asset Dep), ZFV0015 (Asset Proof)
    """
    
    @staticmethod
    def get_currencies(
        sap_client,
        bukrs: str,
        afabe_list: list[str] | None = None,
    ) -> dict[str, str]:
        """
        T093B - currency per depreciation area.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            afabe_list: Filter dep areas (optional, vd ['01', '30'])
        
        Returns:
            dict {AFABE: WAERS}
        """
        from reports.sap_client import query_t093b
        rows = query_t093b(sap_client, bukrs=bukrs, afabe_list=afabe_list)
        return {
            (r.get('AFABE', '') or '').strip(): (r.get('WAERS', '') or '').strip()
            for r in rows
            if (r.get('AFABE', '') or '').strip()
        }
    
    @staticmethod
    def get_assets(
        sap_client,
        bukrs: str,
        fields: list[str],
        probe_optional: bool = True,
        anln1_list: list[str] | None = None,
        anlkl_list: list[str] | None = None,
    ) -> list[dict]:
        """
        ANLA - asset master records (raw rows).
        
        Caller can pass `fields` list de specify columns needed. Khi 
        `probe_optional=True`, service se probe optional fields (V010 missing).
        Khi field khong ton tai, value se la empty string.
        
        Caller tu filter SELECT-OPTIONS (ANLN1/ANLN2/ANLKL/LIFNR ranges)
        Python-side neu can (varies per report).
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            fields: List fields can lay (vd ['BUKRS','ANLN1','ANLN2','TXT50','KOSTL'])
            probe_optional: Probe field-by-field neu V010 missing fields (default True)
            anln1_list: Filter ANLN1 SAP-side (optional)
            anlkl_list: Filter ANLKL SAP-side (optional)
        
        Returns:
            list[dict] raw ANLA rows
        """
        from reports.sap_client import query_anla
        return query_anla(
            sap_client,
            fields=fields,
            bukrs=bukrs,
            anln1_list=anln1_list,
            anlkl_list=anlkl_list,
            probe_optional=probe_optional,
        )
    
    @staticmethod
    def get_depreciation_terms(
        sap_client,
        bukrs: str,
        afabe_list: list[str] | None = None,
        fields: list[str] | None = None,
    ) -> dict[tuple, dict]:
        """
        ANLB - depreciation terms, latest BDATU per (ANLN1, ANLN2, AFABE).
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            afabe_list: Filter dep areas (vd ['01', '30'])
            fields: Override fields (default ANLB_FIELDS_DEFAULT)
        
        Returns:
            dict {(ANLN1, ANLN2, AFABE): latest_row}
        """
        from reports.sap_client import query_anlb
        return query_anlb(
            sap_client,
            bukrs=bukrs,
            afabe_list=afabe_list,
            fields=fields,
            latest_only=True,
        )
    
    @staticmethod
    def get_insurance(
        sap_client,
        bukrs: str,
        fields: list[str] | None = None,
    ) -> dict[tuple, dict]:
        """
        ANLV - asset insurance, latest BDATU per (ANLN1, ANLN2).
        
        ANLV co BDATU field cho thoi han hieu luc. Service tu loc latest record
        per asset.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            fields: Override fields (default ['BUKRS','ANLN1','ANLN2','VSART','BDATU'])
        
        Returns:
            dict {(ANLN1, ANLN2): latest_row}
        """
        from reports.sap_client import query_anlv, _filter_latest_by_bdatu
        if fields is None:
            fields = ['BUKRS', 'ANLN1', 'ANLN2', 'VSART', 'BDATU']
        rows = query_anlv(sap_client, bukrs=bukrs, fields=fields)
        return _filter_latest_by_bdatu(rows, ['ANLN1', 'ANLN2'], 'BDATU')
    
    @staticmethod
    def get_time_dep_allocation(
        sap_client,
        bukrs: str,
        fields: list[str] | None = None,
    ) -> dict[tuple, dict]:
        """
        ANLZ - time-dependent allocation (Cost Center, Location, Room).
        
        Trong V010 S/4HANA, cac fields KOSTL/STORT/RAUMN nam o ANLZ chu khong phai
        ANLA. Service tu loc latest BDATU per (ANLN1, ANLN2).
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            fields: Override fields (default cua query_anlz)
        
        Returns:
            dict {(ANLN1, ANLN2): latest_row}
        """
        from reports.sap_client import query_anlz
        return query_anlz(
            sap_client,
            bukrs=bukrs,
            fields=fields,
            latest_only=True,
        )
    
    @staticmethod
    def get_vendor_names(
        sap_client,
        lifnr_list: list[str],
    ) -> dict[str, str]:
        """
        Map LIFNR -> NAME1 qua LFA1 + ADRC (latest DATE_FROM per ADDRNUMBER).
        
        Args:
            sap_client: SAPClient instance
            lifnr_list: List vendor numbers
        
        Returns:
            dict {LIFNR: NAME1}
        """
        if not lifnr_list:
            return {}
        from reports.sap_client import get_vendor_names
        return get_vendor_names(sap_client, lifnr_list)


class AssetTransactionService:
    """
    Asset Transaction services - period values for assets.
    
    Methods:
      - get_cumulative_values: ANLC (Yearly cumulative balance per dep area)
      - get_monthly_depreciation: ANLP (Monthly depreciation per period)
      - get_base_value_pct: ANLBZW with BZWPRZ integer recovery
    
    Dung boi: ZFV0007 (Fixed Asset Dep)
    """
    
    @staticmethod
    def get_cumulative_values(
        sap_client,
        bukrs: str,
        gjahr: str,
        afabe_list: list[str],
        fields: list[str] | None = None,
    ) -> dict[tuple, dict]:
        """
        ANLC - asset values for fiscal year.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            gjahr: Fiscal year
            afabe_list: List dep areas (vd ['01', '30'])
            fields: Override fields (default in query_anlc)
        
        Returns:
            dict {(ANLN1, ANLN2, AFABE): row}
            Cac amount fields da duoc parse Decimal.
        """
        from reports.sap_client import query_anlc
        rows = query_anlc(
            sap_client,
            bukrs=bukrs,
            gjahr=gjahr,
            afabe_list=afabe_list,
            fields=fields,
            parse_amounts=True,
        )
        result: dict[tuple, dict] = {}
        for r in rows:
            key = (
                (r.get('ANLN1', '') or '').strip(),
                (r.get('ANLN2', '') or '').strip(),
                (r.get('AFABE', '') or '').strip(),
            )
            if key[0]:
                result[key] = r
        return result
    
    @staticmethod
    def get_monthly_depreciation(
        sap_client,
        bukrs: str,
        gjahr: str,
        period,  # int hoac str
        afaber_list: list[str],
        afbnr: str = '01',
        fields: list[str] | None = None,
    ) -> dict[tuple, dict]:
        """
        ANLP - monthly depreciation values per period.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            gjahr: Fiscal year
            period: Period (int 1-12 hoac str)
            afaber_list: List dep areas (vd ['01', '30'])
            afbnr: AFA dep run number (default '01')
            fields: Override fields
        
        Returns:
            dict {(ANLN1, ANLN2, AFABER, PERAF): row}
            Cac amount fields da duoc parse Decimal.
        """
        from reports.sap_client import query_anlp
        rows = query_anlp(
            sap_client,
            bukrs=bukrs,
            gjahr=gjahr,
            period=str(period),
            afaber_list=afaber_list,
            afbnr=afbnr,
            fields=fields,
            parse_amounts=True,
        )
        result: dict[tuple, dict] = {}
        for r in rows:
            key = (
                (r.get('ANLN1', '') or '').strip(),
                (r.get('ANLN2', '') or '').strip(),
                (r.get('AFABER', '') or '').strip(),
                (r.get('PERAF', '') or '').strip(),
            )
            if key[0]:
                result[key] = r
        return result
    
    @staticmethod
    def get_base_value_pct(
        sap_client,
        bukrs: str,
        afabe: str,
        bgjahr: str = '9999',
    ) -> dict[tuple, dict]:
        """
        ANLBZW - base value percentage per asset.
        
        IMPORTANT: Function nay encapsulate BZWPRZ integer recovery workaround.
        Trong V010, RFC RFC_READ_TABLE truncate BZWPRZ -> sap_client function da
        implement positional merge fallback via single read_table call (fixed bug
        BZWPRZ misalignment).
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            afabe: Depreciation area
            bgjahr: Begin fiscal year (default '9999' = all years)
        
        Returns:
            dict by key (varies - see query_anlbzw return type)
        """
        from reports.sap_client import query_anlbzw
        return query_anlbzw(
            sap_client,
            bukrs=bukrs,
            afabe=afabe,
            bgjahr=bgjahr,
        )
    
    # -------------------------------------------------------------------------
    # ZFV0015 methods (Batch 6) - Asset Document Trace
    # -------------------------------------------------------------------------
    
    @staticmethod
    def get_doc_headers(
        sap_client,
        bukrs: str,
        gjahr: str,
        monat: str | None = None,
        fields: list[str] | None = None,
    ) -> list[dict]:
        """
        ANEK - Asset Document Header.
        
        Mỗi posting len asset tao 1 ANEK record. Field key:
        (BUKRS, ANLN1, ANLN2, GJAHR, LNRAN). BUDAT/BLDAT/BZDAT la posting dates.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            gjahr: Fiscal year
            monat: Period filter (optional). NOTE: thuong load ALL year (no monat
                   filter) vi BUDAT co the khac MONAT cua transaction.
            fields: Override fields (default ANEK_FIELDS_CORE)
        
        Returns:
            list[dict] ANEK rows
        """
        from reports.sap_client import query_anek
        return query_anek(
            sap_client,
            bukrs=bukrs,
            gjahr=gjahr,
            monat=monat,
            fields=fields,
            probe_optional=True,
        )
    
    @staticmethod
    def get_posting_values(
        sap_client,
        bukrs: str,
        gjahr: str,
        afabe_list: list[str] | None = None,
    ) -> list[dict]:
        """
        ANEPV - Asset Document Posting Values (per dep area).
        
        ANEPV chua amount (ANBTR) va depreciation impact (NAFAV) per area per
        transaction. Caller iterate de build transaction list.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            gjahr: Fiscal year
            afabe_list: Filter dep areas (vd ['01', '30'])
        
        Returns:
            list[dict] ANEPV rows voi BUKRS, ANLN1, ANLN2, GJAHR, LNRAN,
            AFABE, ANBTR, NAFAV, BWASL, BELNR, BZDAT, ...
        """
        from reports.sap_client import get_anepv_data
        return get_anepv_data(
            sap_client,
            bukrs=bukrs,
            gjahr=gjahr,
            afabe_list=afabe_list,
        )
    
    @staticmethod
    def get_transaction_types(
        sap_client,
        spras: str = 'E',
    ) -> dict[str, str]:
        """
        TABWT - Asset Transaction Type texts.
        
        Map BWASL (transaction type code, vd '100', '210', '341') -> BTXT (text mo ta).
        Service tra ve dict da build san.
        
        Args:
            sap_client: SAPClient instance
            spras: Language (default 'E')
        
        Returns:
            dict {BWASL: BTXT}
        """
        from reports.sap_client import query_tabwt
        rows = query_tabwt(sap_client, spras=spras)
        result: dict[str, str] = {}
        for r in rows:
            bwasl = (r.get('BWASL', '') or '').strip()
            btxt = (r.get('BTXT', '') or '').strip()
            if bwasl and bwasl not in result:
                result[bwasl] = btxt
        return result
    
    @staticmethod
    def get_reverse_docs(
        sap_client,
        bukrs: str,
        gjahr: str,
        belnr_list: list[str],
    ) -> dict[str, str]:
        """
        BKPF - lookup reverse document (STBLG) cho list FI document numbers.
        
        Used by ZFV0015 de show reversal info trong proof list.
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            gjahr: Fiscal year
            belnr_list: List FI document numbers to check
        
        Returns:
            dict {BELNR: STBLG} - chi co entries cua docs co STBLG (reversed)
        """
        if not belnr_list:
            return {}
        from reports.sap_client import get_bkpf_reverse_docs
        return get_bkpf_reverse_docs(
            sap_client,
            bukrs=bukrs,
            gjahr=gjahr,
            belnr_list=belnr_list,
        )
    
    @staticmethod
    def get_fi_doc_map(
        sap_client,
        bukrs: str,
        gjahr: str,
        anln1_list: list[str],
    ) -> dict[tuple, str]:
        """
        BSEG - map asset (ANLN1, ANLN2, BWASL) -> FI document number.
        
        V010 S/4HANA: ANEK.BELNR va ANEP.BELNR la internal asset doc number.
        FI doc that su nam trong BSEG (link qua ANLN1+ANLN2). Service lookup
        BSEG de resolve FI doc number cho proof list display.
        
        Tien hanh sau khi loc danh sach ANLN1 (chi assets thuc su can lookup).
        
        Args:
            sap_client: SAPClient instance
            bukrs: Company Code
            gjahr: Fiscal year
            anln1_list: List asset numbers (ANLN1) need FI doc resolve
        
        Returns:
            dict voi 2 levels of keys:
              - (ANLN1, ANLN2, BWASL): FI BELNR (specific match)
              - (ANLN1, ANLN2): FI BELNR (general fallback)
        """
        if not anln1_list:
            return {}
        from reports.sap_client import get_bseg_asset_fi_docs
        return get_bseg_asset_fi_docs(
            sap_client,
            bukrs=bukrs,
            gjahr=gjahr,
            anln1_list=anln1_list,
        )


class EvalGroupTextService:
    """
    T087T - Evaluation Group text lookup.
    
    Eval groups (ORDxx) la categorization fields trong asset master.
    Mỗi ORD co list of possible values + short text mapping.
    
    Dung boi: ZFV0007 (Fixed Asset Dep)
    """
    
    @staticmethod
    def get_texts(
        sap_client,
        ordnr: str,
        spras: str = 'E',
    ) -> dict[str, str]:
        """
        T087T - text mapping for one evaluation group number.
        
        Args:
            sap_client: SAPClient instance
            ordnr: Eval group number (vd '3' cho ORD43, '1' cho ORD41)
            spras: Language (default 'E')
        
        Returns:
            dict {EVAL_GRP_VALUE: SHORT_TEXT}
        """
        from reports.sap_client import query_t087t
        return query_t087t(sap_client, ordnr=ordnr, spras=spras)


# =============================================================================
# UTILITY FUNCTIONS
# =============================================================================

def parse_decimal(value) -> Decimal:
    """
    Convert SAP numeric value (str, int, float, None) sang Decimal.
    
    Handle gracefully:
      - None, '' -> Decimal('0')
      - Trailing minus '123-' -> Decimal('-123')
      - Invalid input -> Decimal('0') (khong raise)
    
    Replicate behavior cua sap_client._parse_decimal (private helper).
    """
    if value is None or value == '':
        return Decimal('0')
    try:
        s = str(value).strip()
        if not s:
            return Decimal('0')
        # SAP trailing minus convention
        if s.endswith('-'):
            s = '-' + s[:-1]
        return Decimal(s)
    except Exception:
        return Decimal('0')


def parse_sap_date(date_str: str) -> date | None:
    if not date_str or len(date_str.strip()) != 8:
        return None
    try:
        s = date_str.strip()
        return date(int(s[0:4]), int(s[4:6]), int(s[6:8]))
    except (ValueError, IndexError):
        return None


def date_to_sap_str(d) -> str:
    if d is None:
        return ''
    return d.strftime('%Y%m%d')
