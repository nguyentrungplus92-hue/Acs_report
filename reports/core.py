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
    
    Tùy theo mode:
    - Monthly Report (mode='M'):
        amount_a = HSL của tháng hiện tại
        amount_b = tổng từ period 1 → period hiện tại (hoặc 7 → period nếu MONAT >= 7)
        amount_c = 0 (không dùng)
    - Fiscal Year-end Report (mode='Y'):
        amount_a = HSL07 + ... + HSL12 (Second half: Oct-Mar)
        amount_b = HSL01 + ... + HSL12 (Fiscal year: Apr-Mar)
        amount_c = HSL01 + ... + HSL06 (First half: Apr-Sep)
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
    currency: str = ''   # Filter theo RTCUR (USD/JPY/VND), '' = tat ca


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
        from reports.sap_client import get_glt0_data
        
        kwargs = dict(
            sap=sap_client,
            bukrs=self.params.bukrs,
            fiscal_year=self.params.fiscal_year,
            rldnr=self.params.rldnr,
            rrcty=self.params.rrcty,
            rvers=self.params.rvers,
            rpmax=self.params.rpmax,
            business_areas=self.params.business_areas,
        )
        import inspect
        sig = inspect.signature(get_glt0_data)
        if 'currency' in sig.parameters:
            kwargs['currency'] = getattr(self.params, 'currency', '') or ''
        
        rows = get_glt0_data(**kwargs)
        
        cache: dict[str, list[dict]] = defaultdict(list)
        for row in rows:
            cache[row['RACCT']].append(row)
        
        self._cache = dict(cache)
        self._loaded = True

    # -------------------------------------------------------------------------
    # Balance Sheet methods (giữ nguyên cho ZRFV0001)
    # -------------------------------------------------------------------------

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
    
    # -------------------------------------------------------------------------
    # Helper for ZFV0003 - list accounts in range
    # -------------------------------------------------------------------------
    
    def list_accounts_in_range(
        self,
        account_from: str,
        account_to: str | None = None,
    ) -> list[str]:
        """
        Liet ke tat ca accounts da co transaction trong range [account_from, account_to].
        Dung cho ZFV0003 de expand Account Interval thanh tung account.
        
        Returns: list account numbers, sorted asc.
        """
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

    # -------------------------------------------------------------------------
    # P&L methods (cho ZRFV0002)
    # -------------------------------------------------------------------------

    def get_pl_amounts(
        self,
        account: str,
        mode: str,
        monat: int,
    ) -> PLAmounts:
        """
        Tính P&L amounts cho 1 account.
        
        Args:
            account: G/L Account number
            mode: 'M' = Monthly Report, 'Y' = Fiscal Year-end Report
            monat: Fiscal period (1-12) - chỉ dùng cho mode 'M'
        
        Tương đương READ_GLT0_DATA_RTN trong ZRFV0002.
        """
        if not self._loaded:
            raise RuntimeError("Cần gọi load(sap_client) trước")
        
        records = self._cache.get(account, [])
        return self._aggregate_pl_records(records, mode, monat, 'HSL')

    def get_pl_amounts_for_range(
        self,
        account_from: str,
        account_to: str,
        mode: str,
        monat: int,
    ) -> PLAmounts:
        """P&L amounts cho 1 range tài khoản."""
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
    def _aggregate_pl_records(
        records: list[dict],
        mode: str,
        monat: int,
        prefix: str,
    ) -> PLAmounts:
        """
        Tính amount_a/b/c từ list records.
        
        Logic ABAP:
        Mode 'M' (Monthly):
            DO WKG-MONAT TIMES.
                IF WKG-MONAT >= 7. CHECK SY-INDEX >= 7. ENDIF.
                WKL-AMOUNTA = HSL[idx]
                WKL-AMOUNTB += HSL[idx]
        Mode 'Y' (Year-end):
            DO 12 TIMES.
                IF idx 1-6: AMOUNTC += HSL[idx]
                IF idx 7-12: AMOUNTA += HSL[idx]
                AMOUNTB += HSL[idx]  (always)
        """
        amount_a = Decimal('0')
        amount_b = Decimal('0')
        amount_c = Decimal('0')
        
        if mode == 'M':
            # Monthly Report
            for rec in records:
                rec_a = Decimal('0')
                rec_b = Decimal('0')
                
                for idx in range(1, monat + 1):
                    # Skip period 1-6 nếu monat >= 7 (chỉ tính từ period 7 trở đi)
                    if monat >= 7 and idx < 7:
                        continue
                    
                    val = rec.get(f'{prefix}{idx:02d}', Decimal('0'))
                    rec_a = val           # AMOUNTA = HSL của period cuối cùng
                    rec_b += val          # AMOUNTB = sum
                
                amount_a += rec_a
                amount_b += rec_b
        
        else:  # mode == 'Y' (Fiscal Year-end)
            for rec in records:
                rec_a = Decimal('0')
                rec_b = Decimal('0')
                rec_c = Decimal('0')
                
                for idx in range(1, 13):
                    val = rec.get(f'{prefix}{idx:02d}', Decimal('0'))
                    
                    if 1 <= idx <= 6:
                        rec_c += val      # First half (Apr-Sep)
                    if 7 <= idx <= 12:
                        rec_a += val      # Second half (Oct-Mar)
                    rec_b += val          # Full fiscal year
                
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
# 5. GLPCT AGGREGATOR (qua SAP RFC) - Profit Center Totals
# =============================================================================

@dataclass(frozen=True)
class GLPCTQueryParams:
    """Params query GLPCT."""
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

    def load(self, sap_client):
        from reports.sap_client import get_glpct_data
        
        if not self.params.profit_centers:
            self._records = []
            self._loaded = True
            return
        
        rows = get_glpct_data(
            sap=sap_client,
            bukrs=self.params.bukrs,
            fiscal_year=self.params.fiscal_year,
            profit_centers=self.params.profit_centers,
            rldnr=self.params.rldnr,
            rrcty=self.params.rrcty,
            rvers=self.params.rvers,
            stagr=self.params.stagr,
        )
        
        self._records = rows
        self._loaded = True

    def get_pl_amounts(self, mode: str, monat: int) -> PLAmounts:
        """Tính P&L amounts từ GLPCT (tương đương READ_GLPCT_DATA_RTN)."""
        if not self._loaded:
            raise RuntimeError("Cần gọi load(sap_client) trước")
        
        records = [r for r in self._records if r.get('RBUKRS') == self.params.bukrs]
        return GLT0Aggregator._aggregate_pl_records(records, mode, monat, 'MSL')


# =============================================================================
# 6. CEPC SERVICE - Profit Center Master Data
# =============================================================================

class CEPCService:
    """Service lấy danh sách Profit Centers cho 1 Controlling Area."""

    @classmethod
    def list_profit_centers(cls, sap_client, kokrs: str) -> list[str]:
        """
        Lấy danh sách PRCTR cho 1 Controlling Area.
        Tương đương SELECT_CEPC_RTN trong ABAP.
        """
        from reports.sap_client import get_cepc_data
        
        rows = get_cepc_data(sap=sap_client, kokrs=kokrs)
        
        seen = set()
        result = []
        for row in rows:
            prctr = row.get('PRCTR', '').strip()
            if prctr and prctr not in seen:
                seen.add(prctr)
                result.append(prctr)
        
        return result


# =============================================================================
# 7. FS VERSION (qua SAP RFC)
# =============================================================================

NODE_TYPE_ROOT = 'R'
NODE_TYPE_POSITION = 'P'
NODE_TYPE_ACCOUNT_INTERVAL = 'A'
NODE_TYPE_GL_ACCOUNT = 'G'

# Page index constants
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
    page_index: int = 0      # 1=Assets, 2=Liab+Equity, 3=P&L
    index: int = 0
    tlevel: int = 0
    pos_id: int | None = None
    is_summable: bool = True    # SUMME flag tu FAGL_011PC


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
    """Service đọc FS Version từ SAP qua RFC."""

    # Container patterns
    ASSETS_CONTAINER_PATTERN = '0'      # 0XXX-1XXX
    LIAB_CONTAINER_PATTERN = '2'        # 2XXX-3XXX
    PL_CONTAINER_PATTERN = '4'          # 4XXX-9XXX (P&L)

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
        """
        Gán page_index:
        - Page 1 = Assets (container '0XXX-1XXX')
        - Page 2 = Liabilities + Equity (container '2XXX-3XXX')
        - Page 3 = P&L (container '4XXX-9XXX')
        """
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
        # SUMME flag tu FAGL_011PC: 'X' = display sum, blank = no display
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
# 8. BASE REPORT (Template Method Pattern)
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
    """Render PDF từ HTML template dùng pdfkit + wkhtmltopdf."""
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
        """
        Args:
            orientation: 'Landscape' (default, cho B/S) hoặc 'Portrait' (cho P&L line-size 170)
        """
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
# 10. T011 + SKAT SERVICES (cho ZFV0003 - Expenses List)
# =============================================================================
#
# Tuong duong:
#   - SELECT_T011_RTN: lay KTOPL (Chart of Accounts) cua FS Version
#   - GET_SKAT_TXT50_RTN: lay G/L Account long text (TXT50)
#
# =============================================================================


@dataclass(frozen=True)
class GLAccountText:
    """G/L Account long text."""
    saknr: str
    txt50: str


class T011Service:
    """Service lay info FS Version (T011) - dung de biet Chart of Accounts."""
    
    @classmethod
    def get_chart_of_accounts(cls, sap_client, versn: str) -> str:
        """
        Lay KTOPL (Chart of Accounts) cua 1 FS Version.
        
        Tuong duong SELECT_T011_RTN trong ABAP:
            SELECT SINGLE KTOPL ERGAK FROM T011 WHERE VERSN = PA-VERSN
        
        Returns:
            KTOPL string, vd 'V001' hoac '' neu khong tim thay
        """
        from reports.sap_client import get_t011_info
        
        info = get_t011_info(sap_client, versn)
        if not info:
            return ''
        return info.get('ktopl', '')


class SKATService:
    """Service lay G/L Account long text tu SKAT."""
    
    @classmethod
    def get_account_texts(
        cls,
        sap_client,
        ktopl: str,
        accounts: list[str],
        spras: str = 'E',
    ) -> dict[str, str]:
        """
        Lay TXT50 cho mot list accounts.
        
        Tuong duong loop GET_SKAT_TXT50_RTN trong ABAP, nhung gop thanh 1 query
        de toi uu performance.
        
        Args:
            sap_client: SAPClient instance
            ktopl: Chart of Accounts (vd 'V001')
            accounts: List G/L Account numbers can lay text
            spras: Language code (default 'E' = English)
        
        Returns:
            dict {saknr: txt50}
        """
        from reports.sap_client import get_skat_data
        
        if not accounts or not ktopl:
            return {}
        
        # Dedupe accounts
        accounts = list(set(accounts))
        
        rows = get_skat_data(
            sap=sap_client,
            ktopl=ktopl,
            accounts=accounts,
            spras=spras,
        )
        
        # Build dict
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
        """
        Lay TAT CA accounts (cung TXT50) trong CoA thuoc cac ranges.
        
        Dung cho ZFV0003 de liet ke day du accounts trong report 
        (ke ca accounts KHONG co transaction trong nam).
        
        Args:
            sap_client: SAPClient instance
            ktopl: Chart of Accounts
            ranges: List of (from, to) tuples
            spras: Language code
        
        Returns:
            dict {saknr: txt50} - tat ca accounts thuoc bat ky range nao
        """
        from reports.sap_client import get_skat_accounts_in_ranges
        
        if not ranges or not ktopl:
            return {}
        
        return get_skat_accounts_in_ranges(
            sap=sap_client,
            ktopl=ktopl,
            ranges=ranges,
            spras=spras,
        )


# =============================================================================
# 11. BKPF/BSEG/T003T/PARTNER NAME SERVICES (cho ZFV0004 - Print Document)
# =============================================================================
#
# Tuong duong:
#   - GET_DOC_DATA: BKPF + BSEG queries
#   - GET_T003T: Document type texts
#   - KOART-based partner name lookup (D=Customer, K=Vendor, A=Asset)
#
# =============================================================================


@dataclass(frozen=True)
class DocumentItemData:
    """1 item trong 1 document."""
    buzei: int           # Item number
    sgtxt: str           # Text
    hkont: str           # G/L Account
    txt50: str           # Account description (tu SKAT)
    name1: str           # Partner name (Customer/Vendor) hoac Asset name
    kostl: str           # Cost Center
    shkzg: str           # 'S' = Debit, 'H' = Credit
    wrbtr: Decimal       # Amount in document currency
    dmbtr: Decimal       # Amount in local currency
    
    @property
    def amount_debit(self) -> Decimal:
        """Amount cho cot Debit Local (Soll)."""
        return self.dmbtr if self.shkzg == 'S' else Decimal('0')
    
    @property
    def amount_credit(self) -> Decimal:
        """Amount cho cot Credit Local (Haben)."""
        return self.dmbtr if self.shkzg == 'H' else Decimal('0')
    
    @property
    def signed_wrbtr(self) -> Decimal:
        """WRBTR co dau (negative neu credit, giong ABAP)."""
        return -self.wrbtr if self.shkzg == 'H' else self.wrbtr


@dataclass
class DocumentHeaderData:
    """1 document header voi tat ca items."""
    blart: str                    # Doc type
    bldat: date | None            # Doc date
    budat: date | None            # Posting date
    belnr: str                    # Doc number
    usnam: str                    # User
    waers: str                    # Currency
    kursf: Decimal                # Exchange rate (luon positive de display)
    bltxt: str                    # 'SA(GL Document)' - format from BLART + LTEXT
    items: list[DocumentItemData] = field(default_factory=list)
    # NEW: Flag de template biet co show dau '/' truoc EX-Rate hay khong.
    # SAP UI convention:
    #   - True: KURSF raw positive (direct quotation, vd VND 26.26800) → show '/26.26800'
    #   - False: KURSF raw negative (indirect, vd VND -0.03807) hoac computed (JPY overflow case)
    #     → show value khong co '/'
    kursf_show_slash: bool = False
    
    @property
    def total_wrbtr(self) -> Decimal:
        """Tong WRBTR (debit only - giong ABAP)."""
        return sum(
            (it.wrbtr for it in self.items if it.shkzg == 'S'),
            Decimal('0'),
        )
    
    @property
    def total_debit(self) -> Decimal:
        """Tong amount Debit Local."""
        return sum((it.amount_debit for it in self.items), Decimal('0'))
    
    @property
    def total_credit(self) -> Decimal:
        """Tong amount Credit Local."""
        return sum((it.amount_credit for it in self.items), Decimal('0'))


class T003TService:
    """Service lay text mo ta Document Type."""
    
    @classmethod
    def get_doctype_texts(
        cls, sap_client, spras: str = 'E'
    ) -> dict[str, str]:
        """
        Lay text mo ta cho tat ca Document Types.
        
        Tuong duong ABAP:
            SELECT BLART LTEXT FROM T003T WHERE SPRAS = SY-LANGU.
        
        Returns:
            dict {blart: ltext}
            vd: {'SA': 'G/L account document', 'KR': 'Vendor invoice', ...}
        """
        from reports.sap_client import get_t003t_data
        
        rows = get_t003t_data(sap_client, spras=spras)
        result = {}
        for r in rows:
            blart = r.get('BLART', '').strip()
            ltext = r.get('LTEXT', '').strip()
            if blart and ltext:
                result[blart] = ltext
        return result


class PartnerNameService:
    """Service lookup NAME1 cho Customer / Vendor / Asset.
    
    Logic theo ABAP ZRFV0004 GET_DOC_DATA:
        CASE BSEG-KOART.
            WHEN 'D'.  " Customer
                SELECT ADRNR FROM KNA1 → ADRC → NAME1
            WHEN 'K'.  " Vendor
                SELECT ADRNR FROM LFA1 → ADRC → NAME1
            WHEN 'A'.  " Asset
                SELECT TXT50 FROM ANLA
        ENDCASE.
    """
    
    @classmethod
    def get_customer_names(
        cls, sap_client, kunnr_list: list[str]
    ) -> dict[str, str]:
        """
        Lay NAME1 cho list customers.
        Logic: KNA1 → ADRNR → ADRC → NAME1
        
        Returns: dict {kunnr: name1}
        """
        from reports.sap_client import get_kna1_data
        
        if not kunnr_list:
            return {}
        
        # Step 1: KNA1 → ADRNR
        kna1_rows = get_kna1_data(sap_client, kunnr_list)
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
        
        # Step 2: ADRC → NAME1
        adrc_names = cls._get_adrc_names(sap_client, list(set(adrnr_list)))
        
        # Step 3: Map kunnr → name
        result = {}
        for kunnr, adrnr in kunnr_to_adrnr.items():
            if adrnr in adrc_names:
                result[kunnr] = adrc_names[adrnr]
        return result
    
    @classmethod
    def get_vendor_names(
        cls, sap_client, lifnr_list: list[str]
    ) -> dict[str, str]:
        """Lay NAME1 cho list vendors. Logic: LFA1 → ADRNR → ADRC → NAME1."""
        from reports.sap_client import get_lfa1_data
        
        if not lifnr_list:
            return {}
        
        lfa1_rows = get_lfa1_data(sap_client, lifnr_list)
        if not lfa1_rows:
            return {}
        
        lifnr_to_adrnr = {}
        adrnr_list = []
        for r in lfa1_rows:
            lifnr = r.get('LIFNR', '').strip()
            adrnr = r.get('ADRNR', '').strip()
            if lifnr and adrnr:
                lifnr_to_adrnr[lifnr] = adrnr
                adrnr_list.append(adrnr)
        
        if not adrnr_list:
            return {}
        
        adrc_names = cls._get_adrc_names(sap_client, list(set(adrnr_list)))
        
        result = {}
        for lifnr, adrnr in lifnr_to_adrnr.items():
            if adrnr in adrc_names:
                result[lifnr] = adrc_names[adrnr]
        return result
    
    @classmethod
    def get_asset_names(
        cls, sap_client, bukrs: str, asset_keys: list[tuple[str, str]]
    ) -> dict[tuple[str, str], str]:
        """
        Lay TXT50 cho list (ANLN1, ANLN2) tuples.
        
        Tuong duong ABAP:
            SELECT TXT50 FROM ANLA WHERE BUKRS = ... AND ANLN1 = ... AND ANLN2 = ...
        
        Returns: dict {(anln1, anln2): txt50}
        """
        from reports.sap_client import get_anla_data
        
        if not asset_keys:
            return {}
        return get_anla_data(sap_client, bukrs, asset_keys)
    
    @classmethod
    def _get_adrc_names(
        cls, sap_client, adrnr_list: list[str]
    ) -> dict[str, str]:
        """Lay NAME1 tu ADRC cho list addresses."""
        from reports.sap_client import WhereConditionBuilder, ADRC_FIELDS
        
        if not adrnr_list:
            return {}
        
        builder = WhereConditionBuilder()
        BATCH = 30
        
        all_rows = []
        for i in range(0, len(adrnr_list), BATCH):
            batch = adrnr_list[i:i + BATCH]
            where = builder.eq('ADDRNUMBER', batch)
            chunk = sap_client.read_table('ADRC', ADRC_FIELDS, where=where)
            all_rows.extend(chunk)
        
        # Sort by DATE_FROM desc, take latest valid for each ADDRNUMBER
        all_rows.sort(
            key=lambda r: (r.get('ADDRNUMBER', ''), r.get('DATE_FROM', '')),
            reverse=True
        )
        
        result = {}
        for r in all_rows:
            adrnr = r.get('ADDRNUMBER', '').strip()
            name1 = r.get('NAME1', '').strip()
            if adrnr and name1 and adrnr not in result:
                result[adrnr] = name1
        
        return result


class BKPFService:
    """Service lay document headers tu BKPF."""
    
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
        """
        Lay BKPF documents matching cac filters.
        
        Tuong duong ABAP:
            SELECT * FROM BKPF WHERE BUKRS = PM_BUKRS AND GJAHR = PM_GJAHR
                                AND BELNR IN SO_BELNR AND BSTAT = SPACE.
            CHECK SO_BLART AND SO_BUDAT AND SO_CPUDT AND SO_USNAM.
        
        Returns: List[dict] voi BKPF fields.
        """
        from reports.sap_client import get_bkpf_data
        
        return get_bkpf_data(
            sap=sap_client,
            bukrs=bukrs,
            gjahr=gjahr,
            belnr_from=belnr_from, belnr_to=belnr_to,
            blart_from=blart_from, blart_to=blart_to,
            budat_from=budat_from, budat_to=budat_to,
            cpudt_from=cpudt_from, cpudt_to=cpudt_to,
            usnam_from=usnam_from, usnam_to=usnam_to,
        )


class BSEGService:
    """Service lay document items tu BSEG."""
    
    @classmethod
    def get_items(
        cls,
        sap_client,
        bukrs: str,
        gjahr: int,
        belnr_list: list[str],
    ) -> list[dict]:
        """
        Lay BSEG items cho list documents.
        
        Tuong duong ABAP:
            SELECT * FROM BSEG WHERE BUKRS = PM_BUKRS
                                AND GJAHR = PM_GJAHR
                                AND BELNR IN SO_BELNR.
        """
        from reports.sap_client import get_bseg_data
        
        return get_bseg_data(
            sap=sap_client,
            bukrs=bukrs,
            gjahr=gjahr,
            belnr_list=belnr_list,
        )


def parse_sap_date(date_str: str) -> date | None:
    """Parse SAP date YYYYMMDD → date object."""
    if not date_str or len(date_str.strip()) != 8:
        return None
    try:
        s = date_str.strip()
        return date(int(s[0:4]), int(s[4:6]), int(s[6:8]))
    except (ValueError, IndexError):
        return None


def date_to_sap_str(d) -> str:
    """Convert date object → SAP YYYYMMDD."""
    if d is None:
        return ''
    return d.strftime('%Y%m%d')
