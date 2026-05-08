"""
=============================================================================
  ZFV0003 - Expenses List Report (port từ ABAP ZRFV0003)
=============================================================================

Báo cáo Expenses List - hiển thị chi tiết chi phí theo từng CATEGORY.

Logic chính theo ABAP:

1. NODE_READ_RTN: Đọc cây FS Version PCV2
   - Tìm CATEGORY containers (level=2, ergsl='CATEGORY*')
   - Build FINSVER_TAB cho mỗi CATEGORY:
     * Position nodes (P) → group header với marker '*'/'**'/...
     * Account Interval nodes (A) → expand thành từng account riêng
     * G/L Account nodes (G) → 1 account riêng
   - Lookup TXT50 cho mỗi account từ SKAT

2. EDIT_DATA_RTN: Bottom-up aggregate amounts
   - Account → lấy từ GLT0 (HSL01-12)
   - Position → sum từ children (BUFDATA_TAB pattern)

3. WRITE_REPORT_RTN: Render multi-page
   - Mỗi CATEGORY = 1+ pages
   - Hiển thị Account chi tiết + Position subtotal
=============================================================================
"""
from __future__ import annotations
import logging
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal

from django import forms

from reports.core import (
    BaseReport,
    ReportContext,
    ExcelRendererBase,
    CompanyInfoService,
    FSVersionService,
    GLT0Aggregator,
    GLT0QueryParams,
    SKATService,
    T011Service,
    JapaneseFiscalCalendar,
    PLAmounts,
    FSNodeInfo,
    NODE_TYPE_POSITION,
    NODE_TYPE_ACCOUNT_INTERVAL,
    NODE_TYPE_GL_ACCOUNT,
    ValidationError,
    MasterDataNotFoundError,
    FinancialStatementVersionError,
)
from reports.sap_client import SAPClient


log = logging.getLogger(__name__)


# =============================================================================
# CONSTANTS
# =============================================================================

CATEGORY_PREFIX = 'CATEGORY'

MODE_MONTHLY = 'M'
MODE_YEAR_END = 'Y'

DEFAULT_VERSN = 'PCV2'

# So rows toi da tren 1 trang A4 in (do bang test thuc te wkhtmltopdf).
# Tinh toan voi A4 landscape ~210mm cao, margin 5mm:
#   - Header (sap-header-bar + title + period + company + 3 sig boxes 55px) ~30mm
#   - Table header row ~7mm
#   - Moi row data ~5mm (font 8.5pt + padding 3px)
#   - => MAX ~30 rows, dung 24 cho safe (con room cho overflow)
MAX_ROWS_PER_PAGE = 24      # Capacity an toan cua 1 page A4

# Min rows trong 1 chunk de tranh chunk qua nho (cho _find_best_split_point - khong dung nua trong V4)
MIN_CHUNK_SIZE = 5

# Min rows trong CHUNK CUOI - neu < MIN_LAST_CHUNK → shift rows tu chunk truoc
# Vi du: [24, 1] voi MIN_LAST=5 → shift 4 rows → [20, 5]
MIN_LAST_CHUNK = 5

# Search radius (legacy - giu de _find_best_split_point van chay khi balance edge case)
SEARCH_RADIUS = 8


# =============================================================================
# DATACLASSES
# =============================================================================

@dataclass
class ExpensesParams:
    """Tham so dau vao."""
    bukrs: str
    year: int
    month: int
    versn: str = DEFAULT_VERSN
    mode: str = MODE_MONTHLY
    business_areas: list[str] = field(default_factory=list)
    print_date_stamp: bool = False
    hide_zero_accounts: bool = False  # PA-ZEROX
    
    rldnr: str = '00'
    rrcty: str = '0'
    rvers: str = '001'
    rpmax: str = '016'


@dataclass
class ExpensesLineItem:
    """1 dong trong report."""
    sequence: int = 0
    is_position: bool = False
    code: str = ''
    text: str = ''
    level: int = 0
    marker: str = ''
    amount_a: Decimal = Decimal('0')
    amount_b: Decimal = Decimal('0')
    amount_c: Decimal = Decimal('0')
    is_blank: bool = False


@dataclass
class ExpensesPage:
    """1 page = 1 CATEGORY."""
    category_code: str = ''
    title: str = ''
    rows: list[ExpensesLineItem] = field(default_factory=list)


@dataclass
class ExpensesData:
    """Toan bo data."""
    company_code: str = ''
    company_name: str = ''
    currency: str = ''
    period_label: str = ''
    
    show_column_c: bool = False
    column_a_label: str = ''
    column_b_label: str = ''
    column_c_label: str = ''
    
    pages: list[ExpensesPage] = field(default_factory=list)
    total_pages: int = 0
    
    print_date: str = ''
    fs_version: str = ''


# =============================================================================
# DJANGO FORM
# =============================================================================

class ExpensesParamsForm(forms.Form):
    """Form input."""
    
    MODE_CHOICES = [
        (MODE_MONTHLY, 'Monthly Report'),
        (MODE_YEAR_END, 'Fiscal Year-end Report'),
    ]
    
    bukrs = forms.CharField(
        label='Company Code',
        max_length=4,
        initial='V010',
        widget=forms.TextInput(attrs={'placeholder': 'V010'}),
    )
    year = forms.IntegerField(
        label='Year',
        min_value=2000,
        max_value=2099,
        initial=datetime.now().year,
    )
    month = forms.IntegerField(
        label='Month',
        min_value=1,
        max_value=12,
        initial=datetime.now().month,
    )
    business_areas = forms.CharField(
        label='Business Areas',
        required=False,
        help_text='Để trống nếu lấy hết. Nhiều giá trị phân cách bằng dấu phẩy.',
        widget=forms.TextInput(attrs={'placeholder': 'vd: 1000,2000'}),
    )
    versn = forms.CharField(
        label='FS Version',
        max_length=4,
        initial=DEFAULT_VERSN,
    )
    mode = forms.ChoiceField(
        label='Report Mode',
        choices=MODE_CHOICES,
        initial=MODE_MONTHLY,
        widget=forms.RadioSelect,
    )
    hide_zero_accounts = forms.BooleanField(
        label='Hide Account with 0 amount',
        required=False,
        initial=False,
    )
    print_date_stamp = forms.BooleanField(
        label='Date stamp on Report',
        required=False,
        initial=False,
    )
    
    rldnr = forms.CharField(label='Ledger', max_length=2, initial='00')
    rrcty = forms.CharField(label='Record Type', max_length=1, initial='0')
    rvers = forms.CharField(label='Version', max_length=3, initial='001')
    rpmax = forms.CharField(label='Period max', max_length=3, initial='016')
    
    def clean_business_areas(self):
        raw = self.cleaned_data.get('business_areas', '').strip()
        if not raw:
            return []
        return [x.strip() for x in raw.split(',') if x.strip()]
    
    def clean(self):
        cleaned = super().clean()
        mode = cleaned.get('mode')
        month = cleaned.get('month')
        
        if mode == MODE_YEAR_END and month != 3:
            raise forms.ValidationError(
                "Fiscal Year-end Report chỉ chạy được khi Month = 3 (March)."
            )
        
        return cleaned


# =============================================================================
# AGGREGATOR - logic chinh
# =============================================================================

class ExpensesAggregator:
    """
    Aggregator cho Expenses Report.
    
    Logic theo ABAP NODE_READ_RTN + EDIT_DATA_RTN:
    1. Voi moi CATEGORY container:
       - Walk qua tat ca descendants
       - Position node (P) → tao 1 row Position (header)
       - Account Interval (A): expand thanh tung account (lay tu GLT0 cache)
       - Compute amounts bottom-up
    """
    
    def __init__(
        self,
        params: ExpensesParams,
        company,
        fs_tree,
        glt0: GLT0Aggregator,
        fiscal_period: int,
        account_texts: dict[str, str],
        accounts_by_range: dict[tuple[str, str], list[str]] | None = None,
    ):
        self.params = params
        self.company = company
        self.fs_tree = fs_tree
        self.glt0 = glt0
        self.fiscal_period = fiscal_period
        self.account_texts = account_texts
        self.accounts_by_range = accounts_by_range or {}
        self.mode = params.mode
    
    # -------------------------------------------------------------------------
    # Public API
    # -------------------------------------------------------------------------
    
    def build_pages(self) -> list[ExpensesPage]:
        """
        Build danh sach pages.
        
        Logic:
        1. Tim cac CATEGORY containers
        2. Voi moi CATEGORY → build rows (Position + Account)
        3. SPLIT thanh nhieu physical pages dua tren ROWS_PER_PAGE
           (giong SAP - moi trang A4 = 1 page riêng, page numbering toàn cục)
        """
        category_containers = self._find_category_containers()
        
        if not category_containers:
            log.warning("No CATEGORY containers found in FS Version")
            return []
        
        # Step 1: Build rows cho moi CATEGORY (chua split)
        category_rows: list[tuple[FSNodeInfo, list[ExpensesLineItem]]] = []
        for i, container in enumerate(category_containers):
            next_index = (
                category_containers[i + 1].index 
                if i + 1 < len(category_containers) 
                else None
            )
            rows = self._build_rows_for_category(container, next_index)
            if rows:
                category_rows.append((container, rows))
        
        # Step 2: Split thanh physical pages
        return self._split_into_physical_pages(category_rows)
    
    def _split_into_physical_pages(
        self,
        category_rows: list[tuple[FSNodeInfo, list[ExpensesLineItem]]],
    ) -> list[ExpensesPage]:
        """
        Split rows thanh physical pages, moi page max ROWS_PER_PAGE rows.
        
        Logic:
        - Trang DAU cua moi CATEGORY: max ROWS_PER_PAGE_FIRST (it hon vi co header)
        - Trang TIEP THEO cua cung CATEGORY: max ROWS_PER_PAGE_CONTINUE
        - Khi sang CATEGORY moi → bat buoc bat dau page moi
        """
        physical_pages: list[ExpensesPage] = []
        
        for container, rows in category_rows:
            # Split rows cua category nay thanh nhieu physical pages
            chunks = self._chunk_rows(rows)
            
            for chunk_idx, chunk in enumerate(chunks):
                page = ExpensesPage(
                    category_code=container.group,
                    title=container.text or container.group,
                    rows=chunk,
                )
                physical_pages.append(page)
        
        return physical_pages
    
    def _chunk_rows(
        self, 
        rows: list[ExpensesLineItem],
    ) -> list[list[ExpensesLineItem]]:
        """
        Pure FILL MAX strategy + shift rows for min last chunk.
        
        Logic:
        1. Neu TOAN BO category fit trong MAX_ROWS_PER_PAGE → 1 chunk duy nhat
        2. Pure FILL MAX: cu lay dung MAX rows lien tiep
        3. SAU khi xong: kiem tra trang cuoi
           Neu < MIN_LAST_CHUNK → SHIFT rows tu chunk truoc do
           sang chunk cuoi de chunk cuoi = MIN_LAST_CHUNK
        
        Vi du voi MAX=24, MIN_LAST=5:
        - 44 rows → 24+20 (last=20 ≥5 → giu)
        - 59 rows → 24+24+11 (last=11 ≥5 → giu)
        - 75 rows → 24+24+24+3 → SHIFT 2 → 24+24+22+5
        - 25 rows → 24+1 → SHIFT 4 → 20+5
        """
        if not rows:
            return []
        
        n = len(rows)
        
        # Step 1: Neu fit trong 1 page → khong split
        if n <= MAX_ROWS_PER_PAGE:
            return [rows]
        
        # Step 2: Pure FILL MAX - lap day dung MAX rows
        chunks = []
        i = 0
        
        while i < n:
            chunk_end = min(i + MAX_ROWS_PER_PAGE, n)
            chunks.append(rows[i:chunk_end])
            i = chunk_end
        
        # Step 3: Shift rows neu chunk cuoi qua nho
        chunks = self._shift_for_min_last_chunk(chunks)
        
        return chunks
    
    def _shift_for_min_last_chunk(
        self, 
        chunks: list[list[ExpensesLineItem]],
    ) -> list[list[ExpensesLineItem]]:
        """
        Neu chunk cuoi < MIN_LAST_CHUNK, shift rows tu chunk truoc 
        sang chunk cuoi de dat MIN_LAST_CHUNK.
        
        Vi du:
        - [24, 1], MIN_LAST=5 → can shift 4 rows → [20, 5]
        - [24, 24, 24, 3], MIN_LAST=5 → can shift 2 rows → [24, 24, 22, 5]
        """
        if len(chunks) < 2:
            return chunks
        
        last_chunk = chunks[-1]
        if len(last_chunk) >= MIN_LAST_CHUNK:
            return chunks  # OK
        
        needed = MIN_LAST_CHUNK - len(last_chunk)
        prev_chunk = chunks[-2]
        
        # Lay 'needed' rows cuoi cua prev_chunk → chuyen sang dau last_chunk
        if needed >= len(prev_chunk):
            # Edge case: prev_chunk khong du rows → gop het 2 chunks
            # (it khi xay ra vi prev_chunk thuong = MAX)
            chunks[-2] = []
            chunks[-1] = prev_chunk + last_chunk
            # Loai bo chunks rong
            chunks = [c for c in chunks if c]
            return chunks
        
        rows_to_shift = prev_chunk[-needed:]
        chunks[-2] = prev_chunk[:-needed]
        chunks[-1] = rows_to_shift + last_chunk
        
        return chunks
    
    def _find_best_split_point(
        self,
        rows: list[ExpensesLineItem],
        search_start: int,
        search_end: int,
        ideal_end: int,
    ) -> int:
        """
        Tim split point tot nhat trong range [search_start, search_end).
        
        Priority:
        1. Sau Position row (la chi top-level marker '**' hoac '***')
        2. Truoc Position row (de Position bat dau page moi)
        3. Sau bat ky Position nao gan ideal_end
        4. Fallback: split tai ideal_end
        """
        n = len(rows)
        search_end = min(search_end, n)
        
        if search_start >= search_end:
            return min(ideal_end, n)
        
        # Strategy 1: Tim Position row co marker '**' hoac '***' (top-level subtotal)
        # de split SAU no
        best_top_position = -1
        # Strategy 2: Position bat ky 
        best_any_position = -1
        
        for idx in range(search_start, search_end):
            row = rows[idx]
            if row.is_position:
                # Position row - candidate split SAU
                if len(row.marker) >= 2:  # '**' or '***'
                    # Top-level subtotal - split tot nhat
                    if best_top_position == -1 or abs(idx - ideal_end) < abs(best_top_position - ideal_end):
                        best_top_position = idx
                
                if best_any_position == -1 or abs(idx - ideal_end) < abs(best_any_position - ideal_end):
                    best_any_position = idx
        
        # Uu tien Top Position - split SAU no (idx + 1)
        if best_top_position >= 0:
            return best_top_position + 1
        
        # Tiep theo: split SAU bat ky Position nao gan ideal_end
        if best_any_position >= 0:
            return best_any_position + 1
        
        # Fallback: split tai ideal_end (split giua group accounts)
        return min(ideal_end, n)
    
    def _build_rows_for_category(
        self, 
        container: FSNodeInfo, 
        end_index: int | None,
    ) -> list[ExpensesLineItem]:
        """
        Build rows cho 1 CATEGORY (chua split thanh pages).
        
        Logic filter nodes:
        1. node.index > container.index (sau container)
        2. node.index < end_index neu co (truoc next CATEGORY)
        3. node.tlevel > container.tlevel (la descendants - tranh lay nham
           cac CATEGORY containers khac hoac root nodes)
        4. SKIP cac Position nodes co text la 'CATEGORY*' (defensive filter)
        """
        # 1. Lay nodes thuoc CATEGORY (skip container itself)
        nodes_in_category = [
            n for n in self.fs_tree.nodes
            if n.index > container.index 
            and (end_index is None or n.index < end_index)
            and n.tlevel > container.tlevel  # ← MOI: chi lay descendants
            and not n.group.upper().startswith(CATEGORY_PREFIX)  # ← MOI: skip CATEGORY siblings
        ]
        
        if not nodes_in_category:
            return []
        
        # 2. Compute marker map
        position_levels = sorted(set(
            n.tlevel for n in nodes_in_category 
            if n.node_type == NODE_TYPE_POSITION
        ))
        marker_map: dict[int, str] = {}
        for i, lvl in enumerate(reversed(position_levels)):
            marker_count = i + 1
            marker_map[lvl] = '*' * marker_count
        
        # 3. Build expanded items
        expanded_items = self._expand_nodes_to_items(nodes_in_category, marker_map)
        
        # 4. Apply PA-ZEROX filter neu can
        if self.params.hide_zero_accounts:
            expanded_items = self._filter_zero_accounts(expanded_items)
        
        return expanded_items
    
    # -------------------------------------------------------------------------
    # CATEGORY containers detection
    # -------------------------------------------------------------------------
    
    def _find_category_containers(self) -> list[FSNodeInfo]:
        """
        Tim CATEGORY containers. Tuong duong ABAP:
            IF NODE_REC-TLEVEL = 2 AND NODE_REC-TYPE = 'P'
                                   AND NODE_REC-NAME(8) = 'CATEGORY'.
        """
        containers = []
        for node in self.fs_tree.nodes:
            if (node.tlevel == 2 
                and node.node_type == NODE_TYPE_POSITION
                and node.group.upper().startswith(CATEGORY_PREFIX)):
                containers.append(node)
        
        containers.sort(key=lambda n: n.index)
        return containers
    
    # -------------------------------------------------------------------------
    # Build expanded items (Position + Account rows)
    # -------------------------------------------------------------------------
    
    def _expand_nodes_to_items(
        self,
        nodes: list[FSNodeInfo],
        marker_map: dict[int, str],
    ) -> list[ExpensesLineItem]:
        """
        Expand FS nodes thanh ExpensesLineItem list.
        
        Logic giong ABAP NODE_READ_RTN + READ_GLT0_DATA_RTN:
        - Account Interval (A) → expand thanh nhieu accounts (lay tu GLT0)
        - Position (P) → 1 row header voi marker
        - Compute Position amount = sum cua child accounts
        """
        result: list[ExpensesLineItem] = []
        sequence = 0
        
        # Build buffer to track child sums per Position
        # buffer: list of (tlevel, amounts) - cac leaf nodes da process
        buffer: list[tuple[int, PLAmounts]] = []
        
        # Sort by index (top-down trong tree, giong ABAP NODE_TAB order)
        sorted_nodes = sorted(nodes, key=lambda n: n.index)
        
        # Need to process bottom-up (descending tlevel) to aggregate children first
        # Strategy: process all nodes once to compute amounts, then assemble in order
        
        # Pass 1: compute Position amounts bottom-up
        position_amounts: dict[int, PLAmounts] = {}
        # Sort descending tlevel (deeper first)
        for node in sorted(nodes, key=lambda n: (-n.tlevel, n.index)):
            if node.node_type in (NODE_TYPE_ACCOUNT_INTERVAL, NODE_TYPE_GL_ACCOUNT):
                # Leaf - no need to compute, will get from GLT0 directly
                pass
            elif node.node_type == NODE_TYPE_POSITION:
                # Aggregate from immediate children (level + 1)
                amounts = self._sum_children(node, sorted_nodes, position_amounts)
                position_amounts[node.index] = amounts
        
        # Pass 2: build rows in tree order (top-down)
        for node in sorted_nodes:
            if node.node_type == NODE_TYPE_POSITION:
                # Position → 1 header row
                amounts = position_amounts.get(node.index, PLAmounts(
                    account='', amount_a=Decimal('0'), amount_b=Decimal('0'), amount_c=Decimal('0'),
                ))
                marker = marker_map.get(node.tlevel, '')
                
                sequence += 1
                result.append(ExpensesLineItem(
                    sequence=sequence,
                    is_position=True,
                    code='',
                    text=node.text or node.group,
                    level=node.tlevel,
                    marker=marker,
                    amount_a=amounts.amount_a,
                    amount_b=amounts.amount_b,
                    amount_c=amounts.amount_c,
                ))
            
            elif node.node_type == NODE_TYPE_ACCOUNT_INTERVAL:
                # Account Interval → expand thanh tung account
                accounts = self._list_accounts_in_range(node.racct, node.racct_to)
                
                for acct in accounts:
                    amounts = self.glt0.get_pl_amounts(
                        account=acct,
                        mode=self.mode,
                        monat=self.fiscal_period,
                    )
                    txt50 = self.account_texts.get(acct, '')
                    
                    sequence += 1
                    result.append(ExpensesLineItem(
                        sequence=sequence,
                        is_position=False,
                        code=acct,
                        text=txt50,
                        level=node.tlevel,
                        marker='',
                        amount_a=amounts.amount_a,
                        amount_b=amounts.amount_b,
                        amount_c=amounts.amount_c,
                    ))
            
            elif node.node_type == NODE_TYPE_GL_ACCOUNT:
                # Single G/L account
                acct = node.racct
                amounts = self.glt0.get_pl_amounts(
                    account=acct,
                    mode=self.mode,
                    monat=self.fiscal_period,
                )
                txt50 = self.account_texts.get(acct, '')
                
                sequence += 1
                result.append(ExpensesLineItem(
                    sequence=sequence,
                    is_position=False,
                    code=acct,
                    text=txt50,
                    level=node.tlevel,
                    marker='',
                    amount_a=amounts.amount_a,
                    amount_b=amounts.amount_b,
                    amount_c=amounts.amount_c,
                ))
        
        return result
    
    # -------------------------------------------------------------------------
    # Helpers
    # -------------------------------------------------------------------------
    
    def _list_accounts_in_range(
        self, 
        account_from: str, 
        account_to: str,
    ) -> list[str]:
        """
        Lay danh sach accounts trong range tu SKAT (Chart of Accounts master).
        
        Khac voi version cu (lay tu GLT0 cache - chi accounts co transaction),
        version moi liet ke TAT CA accounts trong CoA thuoc range, ke ca accounts
        khong co transaction (de match SAP behavior).
        
        Fallback: neu accounts_by_range trong (SKAT khong load duoc), 
        dung GLT0 cache.
        """
        if not account_from:
            return []
        
        range_key = (account_from, account_to or account_from)
        
        # Lay tu accounts_by_range neu co
        if range_key in self.accounts_by_range:
            return self.accounts_by_range[range_key]
        
        # Fallback: lay tu GLT0 cache (chi accounts co transaction)
        log.debug(f"Range {range_key} khong co trong accounts_by_range, fallback GLT0")
        return self.glt0.list_accounts_in_range(
            account_from=account_from,
            account_to=account_to or account_from,
        )
    
    def _sum_children(
        self,
        parent: FSNodeInfo,
        all_nodes: list[FSNodeInfo],
        position_amounts: dict[int, PLAmounts],
    ) -> PLAmounts:
        """
        Sum amounts tu IMMEDIATE children (level = parent.tlevel + 1).
        
        Children co the la:
        - Position node → lay tu position_amounts[child.index]
        - Account Interval / G/L Account → tinh ngay tu GLT0
        """
        # Tim parent index trong list
        parent_pos = next(
            (i for i, n in enumerate(all_nodes) if n.index == parent.index),
            None
        )
        if parent_pos is None:
            return PLAmounts(account='', amount_a=Decimal('0'), amount_b=Decimal('0'), amount_c=Decimal('0'))
        
        # Tim boundary (next sibling tlevel <= parent.tlevel)
        end_pos = len(all_nodes)
        for i in range(parent_pos + 1, len(all_nodes)):
            if all_nodes[i].tlevel <= parent.tlevel:
                end_pos = i
                break
        
        # Sum tu cac IMMEDIATE children (tlevel = parent.tlevel + 1)
        child_tlevel = parent.tlevel + 1
        total_a = Decimal('0')
        total_b = Decimal('0')
        total_c = Decimal('0')
        
        for i in range(parent_pos + 1, end_pos):
            child = all_nodes[i]
            if child.tlevel != child_tlevel:
                continue
            
            if child.node_type == NODE_TYPE_POSITION:
                # Lay tu position_amounts da compute
                amounts = position_amounts.get(child.index)
                if amounts:
                    total_a += amounts.amount_a
                    total_b += amounts.amount_b
                    total_c += amounts.amount_c
            elif child.node_type == NODE_TYPE_ACCOUNT_INTERVAL:
                # Sum range tu GLT0
                amounts = self.glt0.get_pl_amounts_for_range(
                    account_from=child.racct,
                    account_to=child.racct_to or child.racct,
                    mode=self.mode,
                    monat=self.fiscal_period,
                )
                total_a += amounts.amount_a
                total_b += amounts.amount_b
                total_c += amounts.amount_c
            elif child.node_type == NODE_TYPE_GL_ACCOUNT:
                amounts = self.glt0.get_pl_amounts(
                    account=child.racct,
                    mode=self.mode,
                    monat=self.fiscal_period,
                )
                total_a += amounts.amount_a
                total_b += amounts.amount_b
                total_c += amounts.amount_c
        
        return PLAmounts(
            account='',
            amount_a=total_a,
            amount_b=total_b,
            amount_c=total_c,
        )
    
    def _filter_zero_accounts(
        self, 
        rows: list[ExpensesLineItem],
    ) -> list[ExpensesLineItem]:
        """Filter accounts amount=0 (PA-ZEROX = 'X'). Giu lai Position rows."""
        return [
            r for r in rows 
            if r.is_position or (r.amount_a != 0 or r.amount_b != 0 or r.amount_c != 0)
        ]


# =============================================================================
# REPORT CLASS
# =============================================================================

class ZFV0003Report(BaseReport):
    """Expenses List Report - port tu ABAP ZRFV0003."""
    
    name = 'Expenses List'
    program_id = 'ZFV0003'
    
    def validate(self) -> None:
        params: ExpensesParams = self.params
        
        if not params.bukrs:
            raise ValidationError('bukrs', "Company Code không được để trống.")
        if not 1 <= params.month <= 12:
            raise ValidationError('month', f"Month phải từ 1-12, nhận: {params.month}")
        if params.mode not in (MODE_MONTHLY, MODE_YEAR_END):
            raise ValidationError('mode', f"Mode không hợp lệ: {params.mode}")
        if params.mode == MODE_YEAR_END and params.month != 3:
            raise ValidationError(
                'mode',
                "Fiscal Year-end Report chỉ chạy được khi Month = 3 (March)."
            )
    
    def fetch_data(self) -> dict:
        params: ExpensesParams = self.params
        
        cal = JapaneseFiscalCalendar()
        fp = cal.to_fiscal_period(params.year, params.month)
        
        with SAPClient() as sap:
            # 1. Company info
            company = CompanyInfoService.get(sap, params.bukrs)
            
            # 2. FS Version tree
            fs_tree = FSVersionService(versn=params.versn).load_tree(sap)
            if not fs_tree.nodes:
                raise FinancialStatementVersionError(
                    f"FS Version {params.versn} không có data."
                )
            
            # 3. Chart of Accounts (de query SKAT)
            ktopl = T011Service.get_chart_of_accounts(sap, params.versn)
            log.info(f"FS Version {params.versn} → KTOPL = {ktopl!r}")
            
            # 4. GLT0 - load all year
            glt0 = GLT0Aggregator(
                params=GLT0QueryParams(
                    bukrs=params.bukrs,
                    fiscal_year=fp.fiscal_year,
                    rldnr=params.rldnr,
                    rrcty=params.rrcty,
                    rvers=params.rvers,
                    rpmax=params.rpmax,
                    business_areas=params.business_areas or None,
                ),
                through_period=12,
            )
            glt0.load(sap)
            
            # 5. SKAT - lay TAT CA accounts trong CoA thuoc cac Account Interval ranges
            # Khac voi version cu chi lay accounts co data trong GLT0,
            # version moi liet ke day du de match SAP behavior.
            account_texts = {}
            accounts_by_range: dict[tuple[str, str], list[str]] = {}
            
            if ktopl:
                # Collect all unique ranges tu Account Interval nodes
                ranges_set = set()
                for node in fs_tree.nodes:
                    if node.node_type in (NODE_TYPE_ACCOUNT_INTERVAL, NODE_TYPE_GL_ACCOUNT):
                        if node.racct:
                            range_to = node.racct_to or node.racct
                            ranges_set.add((node.racct, range_to))
                
                ranges = list(ranges_set)
                log.info(f"FS Tree co {len(ranges)} unique account ranges")
                
                if ranges:
                    # Lay tat ca accounts + TXT50 tu SKAT theo ranges
                    account_texts = SKATService.get_accounts_in_ranges(
                        sap, ktopl=ktopl, ranges=ranges, spras='E'
                    )
                    log.info(f"SKAT loaded {len(account_texts)} accounts tu {len(ranges)} ranges")
                    
                    # Build accounts_by_range: cho moi range, list tat ca accounts thuoc range
                    sorted_accounts = sorted(account_texts.keys())
                    for r_from, r_to in ranges:
                        accounts_in_this_range = [
                            acct for acct in sorted_accounts
                            if r_from <= acct <= r_to
                        ]
                        accounts_by_range[(r_from, r_to)] = accounts_in_this_range
        
        return {
            'company': company,
            'fs_tree': fs_tree,
            'glt0': glt0,
            'fiscal_period': fp.fiscal_period,
            'fiscal_year': fp.fiscal_year,
            'account_texts': account_texts,
            'accounts_by_range': accounts_by_range,
        }
    
    def process_data(self, raw_data: dict) -> ExpensesData:
        params: ExpensesParams = self.params
        company = raw_data['company']
        fiscal_period = raw_data['fiscal_period']
        
        aggregator = ExpensesAggregator(
            params=params,
            company=company,
            fs_tree=raw_data['fs_tree'],
            glt0=raw_data['glt0'],
            fiscal_period=fiscal_period,
            account_texts=raw_data['account_texts'],
            accounts_by_range=raw_data.get('accounts_by_range', {}),
        )
        pages = aggregator.build_pages()
        
        # Period label
        month_names = [
            '', 'January', 'February', 'March', 'April', 'May', 'June',
            'July', 'August', 'September', 'October', 'November', 'December'
        ]
        period_label = f"{month_names[params.month]} {params.year}"
        
        # Column labels
        if params.mode == MODE_MONTHLY:
            column_a_label = period_label
            column_b_label = 'total'
            column_c_label = ''
            show_column_c = False
        else:  # MODE_YEAR_END
            column_a_label = 'Second half total'
            column_b_label = 'Fiscal year total'
            column_c_label = 'First half total'
            show_column_c = True
        
        print_date = datetime.now().strftime('%d/%m/%Y') if params.print_date_stamp else ''
        
        return ExpensesData(
            company_code=company.bukrs,
            company_name=company.name,
            currency=company.waers,
            period_label=period_label,
            show_column_c=show_column_c,
            column_a_label=column_a_label,
            column_b_label=column_b_label,
            column_c_label=column_c_label,
            pages=pages,
            total_pages=len(pages),
            print_date=print_date,
            fs_version=params.versn,
        )


# =============================================================================
# EXCEL RENDERER
# =============================================================================

class ExpensesExcelRenderer(ExcelRendererBase):
    """Render Expenses Report ra Excel."""
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        
        data: ExpensesData = context.data
        
        header_fill = PatternFill('solid', fgColor='DBE5F1')
        header_font = Font(bold=True, color='1F3864')
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin'),
        )
        center = Alignment(horizontal='center', vertical='center')
        right = Alignment(horizontal='right')
        left = Alignment(horizontal='left')
        
        for page_idx, page in enumerate(data.pages, start=1):
            sheet_name = page.title[:28] if page.title else f"Page{page_idx}"
            sheet_name = sheet_name.replace('/', '_').replace('\\', '_').replace('?', '').replace('*', '')
            ws = workbook.create_sheet(title=sheet_name)
            
            ws.cell(row=1, column=1, value='Expenses List').font = Font(bold=True, size=14)
            ws.cell(row=2, column=1, value=f"{page.title} ({data.currency})")
            ws.cell(row=3, column=1, value=data.period_label)
            ws.cell(row=4, column=1, value=f"{data.company_code} {data.company_name}")
            ws.cell(row=4, column=5, value=f"Page {page_idx} / {data.total_pages}")
            
            row_idx = 6
            headers = ['Code', 'Item']
            if data.show_column_c:
                headers.append(data.column_c_label)
            headers.append(data.column_a_label)
            headers.append(data.column_b_label)
            
            for col_idx, h in enumerate(headers, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=h)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center
                cell.border = thin_border
            
            for row in page.rows:
                row_idx += 1
                
                if row.is_position:
                    code = ''
                    text = f"{row.marker} {row.text}"
                    is_bold = True
                else:
                    code = row.code
                    text = row.text
                    is_bold = False
                
                ws.cell(row=row_idx, column=1, value=code).alignment = left
                cell_text = ws.cell(row=row_idx, column=2, value=text)
                cell_text.alignment = left
                if is_bold:
                    cell_text.font = Font(bold=True)
                
                col = 3
                if data.show_column_c:
                    val = float(row.amount_c) if row.amount_c else None
                    c = ws.cell(row=row_idx, column=col, value=val)
                    c.number_format = '#,##0.00;-#,##0.00'
                    c.alignment = right
                    col += 1
                
                val_a = float(row.amount_a) if row.amount_a else None
                c = ws.cell(row=row_idx, column=col, value=val_a)
                c.number_format = '#,##0.00;-#,##0.00'
                c.alignment = right
                col += 1
                
                val_b = float(row.amount_b) if row.amount_b else None
                c = ws.cell(row=row_idx, column=col, value=val_b)
                c.number_format = '#,##0.00;-#,##0.00'
                c.alignment = right
            
            ws.column_dimensions['A'].width = 13
            ws.column_dimensions['B'].width = 60
            ws.column_dimensions['C'].width = 18
            ws.column_dimensions['D'].width = 18
            if data.show_column_c:
                ws.column_dimensions['E'].width = 18
