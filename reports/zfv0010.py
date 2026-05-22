"""
=============================================================================
  ZFV0010 - Expense Detail List (CCA)
  (Port tu ABAP ZRFV0010)
=============================================================================

Bao cao chi phi chi tiet theo Cost Center x G/L Account (Group Account).
Layout MA TRAN:
  - Cot: Cost Centers (max 8/page) + cot Total
  - Dong: FINSVER tree nodes (Positions + Account Intervals + G/L Accounts)
    chi giu subtree duoi container '4XXX-9XXX' (P&L only)

Data flow:
  1. ONRKS: lay (OBJNR, KOSTL) cua Company Code
  2. COSP (External, VRGNG='COIN') + COSS (Internal, VRGNG='RKIV')
     - Sum WKG001..WKG012 cho cac period IN PA-MONAT
  3. SKA1: convert KSTAR (Cost Element) -> BILKT (Group Account)
  4. CSKT: Cost Center texts (KTEXT) - filter DATBI >= last_day
  5. PA-KOLEN truncate: KOSTL[:N] -> gom nhom theo N digit dau
  6. FS Version: load tree, filter subtree '4XXX-9XXX'
  7. Aggregate amount cho moi (KOSTL x FINSVER node), bottom-up

V010 convention: KOKRS = BUKRS = V010
=============================================================================
"""
from __future__ import annotations

import logging
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from typing import TypedDict

from django import forms

from reports.core import (
    BaseReport, Renderer, ReportContext,
    ExcelRendererBase,
    JapaneseFiscalCalendar, FiscalPeriod,
    FSVersionTree, FSNodeInfo, FSVersionService,
    CompanyInfoService, CompanyInfo,
    ValidationError,
)


log = logging.getLogger(__name__)


# =============================================================================
# CONSTANTS
# =============================================================================

# Max 8 Cost Centers per page (theo ABAP CON-LMAX = 8)
# Layout SAP goc: 8 CC/page, KHONG co cot Total (mac du ABAP code co setup KOSTL8='Total'
# khi slot 8 vuot N_CC, nhung that ra Total se KHONG hien neu N_CC chia het cho 8)
# Sig boxes (Manager/Chief/Charge) o goc tren ben phai, BEN NGOAI matrix table.
COLUMNS_PER_PAGE = 8

# Cot cuoi cung trong moi page la 'Total' (sum cross-CC trong page)
TOTAL_COLUMN_LABEL = 'Total'

# Default Chart of Accounts (PA-KTOPL)
DEFAULT_KTOPL = 'PCV'

# Default Financial Statement Version (PA-VERSN)
DEFAULT_VERSN = 'WIN1'

# Container name dung de filter subtree (chi giu P&L)
# Theo ABAP: NODE_REC-TLEVEL = 2 AND NODE_REC-TYPE = 'P'
#            AND NODE_REC-NAME(9) = '4XXX-9XXX'
PL_CONTAINER_NAME_PREFIX = '4XXX-9XXX'

# Default values cho COSP/COSS query
DEFAULT_COSP_LEDNR = '00'
DEFAULT_COSP_WRTTP = '04'
DEFAULT_COSP_VERSN = '000'
DEFAULT_COSP_VRGNG = 'COIN'

DEFAULT_COSS_LEDNR = '00'
DEFAULT_COSS_WRTTP = '04'
DEFAULT_COSS_VERSN = '000'
DEFAULT_COSS_VRGNG = 'RKIV'

# Output mode (PA-OUT1/2/3)
OUTPUT_MODE_TOTAL = 'total'        # External + Internal (PA-OUT1)
OUTPUT_MODE_EXTERNAL = 'external'  # External only (PA-OUT2)
OUTPUT_MODE_INTERNAL = 'internal'  # Internal only (PA-OUT3)

# Node types (mirror core.py constants)
NODE_TYPE_POSITION = 'P'
NODE_TYPE_ACCOUNT = 'A'
NODE_TYPE_GL = 'G'

MONTH_NAMES_EN = {
    1: 'January',  2: 'February', 3: 'March',     4: 'April',
    5: 'May',      6: 'June',     7: 'July',      8: 'August',
    9: 'September', 10: 'October', 11: 'November', 12: 'December',
}


# =============================================================================
# PARAMS
# =============================================================================

@dataclass
class ExpenseDetailParams:
    bukrs: str
    gjahr: int
    monat_from: int          # PA-MONAT-LOW
    monat_to: int            # PA-MONAT-HIGH (= monat_from neu single)
    kostl_from: str = ''     # PA-KOSTL-LOW
    kostl_to: str = ''       # PA-KOSTL-HIGH
    kolen: int = 6           # PA-KOLEN: summary digit (1-6)
    versn: str = DEFAULT_VERSN
    output_mode: str = OUTPUT_MODE_TOTAL  # 'total' / 'external' / 'internal'
    print_date_stamp: bool = False
    ktopl: str = DEFAULT_KTOPL
    # COSP filter (PA-LEDSP, WRTSP, VERSP, VRGSP)
    cosp_lednr: str = DEFAULT_COSP_LEDNR
    cosp_wrttp: str = DEFAULT_COSP_WRTTP
    cosp_versn: str = DEFAULT_COSP_VERSN
    cosp_vrgng: str = DEFAULT_COSP_VRGNG
    # COSS filter (PA-LEDSS, WRTSS, VERSS, VRGSS)
    coss_lednr: str = DEFAULT_COSS_LEDNR
    coss_wrttp: str = DEFAULT_COSS_WRTTP
    coss_versn: str = DEFAULT_COSS_VERSN
    coss_vrgng: str = DEFAULT_COSS_VRGNG


class UserContext(TypedDict, total=False):
    username: str
    display_name: str
    is_admin: bool
    allowed_business_areas: list[str]


# =============================================================================
# DOMAIN DATACLASSES
# =============================================================================

@dataclass
class CostCenterColumn:
    """1 cot Cost Center (hoac cot Total) trong matrix."""
    kostl: str          # truncated theo PA-KOLEN, hoac '' neu la cot Total
    ktext: str          # Cost Center name, hoac 'Total' neu la cot Total
    is_total: bool = False
    is_empty: bool = False   # placeholder (no CC, not Total)


@dataclass
class ExpenseCell:
    """1 o trong matrix - gop amount + column meta de template render don gian."""
    amount: Decimal
    is_total: bool = False
    is_empty: bool = False
    
    @property
    def is_zero(self) -> bool:
        return self.amount == 0
    
    @property
    def formatted(self) -> str:
        """
        Format amount theo US convention:
        - 9,796.06   (comma thousand, dot decimal)
        - -9,796.06  (leading minus cho so am)
        - '' (empty string) neu = 0 (de hien blank cell giong SAP)
        """
        if self.is_empty or self.amount == 0:
            return ''
        # Convert Decimal -> float -> format string voi comma thousand + 2 decimals
        # Python's format spec ',.2f' luon dung comma thousand + dot decimal
        return f'{float(self.amount):,.2f}'


@dataclass
class ExpenseRow:
    """1 dong trong matrix - co the la Position (group) hoac Account."""
    code: str                       # GROUP name (vd '4XXX-9XXX') hoac G/L Account
    text: str                       # Group text hoac TXT50
    node_type: str                  # 'P', 'A', 'G'
    tlevel: int                     # Node level trong FS tree
    d_seq: int                      # Display sequence
    # cells[i] tuong ung column[i] - moi cell biet column kind cua no
    cells: list[ExpenseCell] = field(default_factory=list)
    
    @property
    def indent_level(self) -> int:
        """Indent cho col text - depth tu container '4XXX-9XXX' (tlevel=2)."""
        return max(0, self.tlevel - 3)


@dataclass
class ExpensePage:
    """1 page voi max COLUMNS_PER_PAGE-1 Cost Centers + 1 cot Total."""
    page_number: int
    columns: list[CostCenterColumn]   # length = COLUMNS_PER_PAGE
    rows: list[ExpenseRow]            # cac dong da co amounts da fill


@dataclass
class ExpenseDetailData:
    company_code: str
    company_name: str
    currency: str
    fiscal_year: int
    period_label: str           # vd "Fiscal Year 2026  Period 04" hoac "Period 04-06"
    period_label_short: str     # vd "April 2026"
    output_mode_label: str      # vd "Total (External + Internal)"
    print_date: str             # YYYY/MM/DD hoac empty
    pages: list[ExpensePage] = field(default_factory=list)
    total_pages: int = 0


# =============================================================================
# FORM
# =============================================================================

class ExpenseDetailParamsForm(forms.Form):
    bukrs = forms.CharField(
        label='Company Code', max_length=4,
        initial='V010', required=True,
    )
    gjahr = forms.IntegerField(
        label='Fiscal Year',
        min_value=1900, max_value=2100,
        initial=date.today().year, required=True,
    )
    monat_from = forms.IntegerField(
        label='Fiscal Period From',
        min_value=1, max_value=12,
        initial=date.today().month, required=True,
    )
    monat_to = forms.IntegerField(
        label='Fiscal Period To',
        min_value=1, max_value=12,
        initial=date.today().month, required=False,
        help_text='De trong neu chi 1 period',
    )
    kostl_from = forms.CharField(
        label='Cost Center From', max_length=10,
        required=False,
    )
    kostl_to = forms.CharField(
        label='Cost Center To', max_length=10,
        required=False,
    )
    kolen = forms.IntegerField(
        label='Summary digit of Cost Center',
        min_value=1, max_value=6,
        initial=6, required=True,
        help_text='Truncate Cost Center theo N digit dau (1-6)',
    )
    versn = forms.CharField(
        label='Financial Statement Version',
        max_length=4, initial=DEFAULT_VERSN, required=True,
    )
    output_mode = forms.ChoiceField(
        label='Posting Type',
        choices=[
            (OUTPUT_MODE_TOTAL,    'Total (External + Internal)'),
            (OUTPUT_MODE_EXTERNAL, 'External Postings Only'),
            (OUTPUT_MODE_INTERNAL, 'Internal Postings Only'),
        ],
        initial=OUTPUT_MODE_TOTAL, required=True,
    )
    print_date_stamp = forms.BooleanField(
        label='Print date stamp', required=False, initial=False,
    )
    ktopl = forms.CharField(
        label='Chart of Accounts', max_length=4,
        initial=DEFAULT_KTOPL, required=True,
    )
    # Advanced (default DEFAULTS)
    cosp_lednr = forms.CharField(label='COSP Ledger', max_length=2,
        initial=DEFAULT_COSP_LEDNR, required=True)
    cosp_wrttp = forms.CharField(label='COSP Value Type', max_length=2,
        initial=DEFAULT_COSP_WRTTP, required=True)
    cosp_versn = forms.CharField(label='COSP Version', max_length=3,
        initial=DEFAULT_COSP_VERSN, required=True)
    cosp_vrgng = forms.CharField(label='COSP Transaction', max_length=4,
        initial=DEFAULT_COSP_VRGNG, required=True)
    coss_lednr = forms.CharField(label='COSS Ledger', max_length=2,
        initial=DEFAULT_COSS_LEDNR, required=True)
    coss_wrttp = forms.CharField(label='COSS Value Type', max_length=2,
        initial=DEFAULT_COSS_WRTTP, required=True)
    coss_versn = forms.CharField(label='COSS Version', max_length=3,
        initial=DEFAULT_COSS_VERSN, required=True)
    coss_vrgng = forms.CharField(label='COSS Transaction', max_length=4,
        initial=DEFAULT_COSS_VRGNG, required=True)
    
    def clean(self):
        cleaned = super().clean()
        # Neu monat_to bo trong, gan = monat_from (single period)
        if cleaned.get('monat_to') is None:
            cleaned['monat_to'] = cleaned.get('monat_from')
        # Validate range
        mf = cleaned.get('monat_from')
        mt = cleaned.get('monat_to')
        if mf is not None and mt is not None and mt < mf:
            raise forms.ValidationError(
                'Fiscal Period To phai >= Fiscal Period From'
            )
        return cleaned


# =============================================================================
# AGGREGATOR
# =============================================================================

@dataclass
class _CODataRecord:
    """Aggregated CO record: (KOSTL truncated, KSTAR or BILKT) -> amount."""
    kostl: str          # truncated by PA-KOLEN
    kstar: str          # KSTAR after BILKT conversion (or original if no BILKT)
    amount: Decimal


@dataclass
class _FinSverRecord:
    """Mirror ABAP FINSVER_REC - 1 node trong subtree '4XXX-9XXX'."""
    group: str          # GROUP key (P type) hoac empty
    text: str           # Group text or TXT50
    racct: str          # G/L Account (A/G type) hoac empty
    txt50: str          # G/L Account long text
    node_type: str      # 'P', 'A', 'G'
    index: int          # ABAP INDEX (count order)
    d_seq: int          # Display Sequence (bottom-up traversal order)
    tlevel: int
    pos_id: int = 0


class ExpenseDetailAggregator:
    """
    Aggregate CO data theo Cost Center x FS Version node.
    
    Tuong duong ABAP EDIT_DATA_RTN + NODE_READ_RTN + WRITE_REPORT_RTN.
    """
    
    def __init__(
        self,
        params: ExpenseDetailParams,
        tree: FSVersionTree,
        co_data: list[_CODataRecord],
        cost_center_texts: dict[str, str],   # {kostl_truncated: ktext}
        skat_texts: dict[str, str],          # {saknr: txt50}
    ):
        self.params = params
        self.tree = tree
        self.co_data = co_data
        self.cost_center_texts = cost_center_texts
        self.skat_texts = skat_texts
        
        # Set unique KSTARs co data (sau BILKT conversion) - dung de
        # expand FS Version interval [racct_from, racct_to] thanh individual
        # G/L accounts. Theo logic ABAP SELECT_FINSVER_RTN.
        self.co_data_kstars: set[str] = {r.kstar for r in co_data if r.kstar}
        
        # Built during aggregate()
        self._finsver_nodes: list[_FinSverRecord] = []
        # data[(kostl_truncated, d_seq)] = amount
        self._matrix: dict[tuple[str, int], Decimal] = {}
        # data_total[d_seq] = total amount across all cost centers
        self._totals: dict[int, Decimal] = {}
    
    def aggregate(self) -> list[ExpensePage]:
        """Main entry - return list of ExpensePage."""
        # Step 1: Build FINSVER from tree (filter subtree '4XXX-9XXX' only)
        self._build_finsver_from_tree()
        
        # Step 2: Aggregate amounts cho moi (KOSTL, FINSVER node)
        # (su dung 'index' field - traversal order - khong dung d_seq)
        self._aggregate_matrix()
        
        # Step 2.5: Reassign d_seq de Position hien SAU Account children
        # (subtotal-after-detail style, giong SAP)
        self._reassign_d_seq_subtotal_after_detail()
        
        # Step 3: Delete FINSVER nodes khong co data (ABAP "Deletion of unnecessary data")
        self._delete_empty_finsver_nodes()
        
        n_pos = sum(1 for r in self._finsver_nodes if r.node_type == NODE_TYPE_POSITION)
        n_acc = len(self._finsver_nodes) - n_pos
        log.info(f"ZFV0010: {len(self.cost_center_texts)} CC, "
                 f"{n_pos} Position nodes, {n_acc} Account nodes")
        
        # Step 4: Build pages
        return self._build_pages()
    
    def _reassign_d_seq_subtotal_after_detail(self):
        """
        Reassign d_seq de Position hien SAU Account children (subtotal-after-detail).
        
        FAGL_011ZC tra ve top-down DFS:
            Position C000-00 (tlevel=4)  index=1
              Account 4102000000          index=2
              Account 4102500000          index=3
            Position C100-00              index=4
              ...
            Position ZZZZ-ZZ (grand)      index=N
        
        Sau reorder (subtotal-after-detail):
            Account 4102000000     d_seq=1
            Account 4102500000     d_seq=2
            Position C000-00       d_seq=3   ← subtotal SAU children
            ...
            Position ZZZZ-ZZ       d_seq=N   ← grand total cuoi cung
        
        Stack-based algorithm: Process nodes theo INDEX ASC.
        - Account/GL: emit ngay
        - Position: push vao stack
        - Khi gap node moi co tlevel <= top-of-stack.tlevel: pop & emit Position
          (Position cha bao trum subtree da xu ly xong)
        - Cuoi cung pop het stack con lai.
        """
        # Lay snapshot d_seq cu (theo index, da gan trong _build_finsver_from_tree)
        # de remap matrix/totals sau khi reassign.
        nodes_by_index = sorted(self._finsver_nodes, key=lambda r: r.index)
        old_d_seq_by_index = {n.index: n.d_seq for n in nodes_by_index}
        
        # Stack-based reorder
        result_order: list[_FinSverRecord] = []
        position_stack: list[_FinSverRecord] = []
        
        for node in nodes_by_index:
            while position_stack and position_stack[-1].tlevel >= node.tlevel:
                result_order.append(position_stack.pop())
            
            if node.node_type == NODE_TYPE_POSITION:
                position_stack.append(node)
            else:
                result_order.append(node)
        
        while position_stack:
            result_order.append(position_stack.pop())
        
        # Reassign d_seq theo result_order
        for new_d_seq, node in enumerate(result_order, start=1):
            node.d_seq = new_d_seq
        
        # Remap matrix + totals tu old d_seq sang new d_seq
        old_to_new: dict[int, int] = {
            old_d_seq_by_index[n.index]: n.d_seq
            for n in self._finsver_nodes
        }
        
        new_matrix: dict[tuple[str, int], Decimal] = {}
        for (kostl, old_seq), amt in self._matrix.items():
            new_matrix[(kostl, old_to_new.get(old_seq, old_seq))] = amt
        self._matrix = new_matrix
        
        new_totals: dict[int, Decimal] = {}
        for old_seq, amt in self._totals.items():
            new_totals[old_to_new.get(old_seq, old_seq)] = amt
        self._totals = new_totals
    
    # -------------------------------------------------------------------------
    # Step 1: Build FINSVER nodes from FS tree (subtree filter '4XXX-9XXX')
    # -------------------------------------------------------------------------
    
    def _build_finsver_from_tree(self):
        """
        Build _finsver_nodes list theo logic ABAP NODE_READ_RTN.
        
        Filter: chi giu nodes thuoc subtree '4XXX-9XXX' (container P&L tlevel=2).
        Logic theo ABAP:
            - Skip cho den khi gap NODE TLEVEL=2 TYPE=P NAME(9)='4XXX-9XXX' -> set CHKFLG='X'
            - Khi gap NODE TLEVEL=2 TYPE=P NAME(9)<>'4XXX-9XXX' -> clear CHKFLG
            - Chi process nodes khi CHKFLG='X'
        """
        in_pl_subtree = False
        count = 0
        d_seq = 0
        pos_id_counter = 0
        prev_tlevel = 0
        # last_racct used in ABAP to skip duplicate G accounts
        last_racct = ''
        
        for raw in self.tree.nodes:
            node_type = self._normalize_node_type(raw)
            group_or_account = (raw.group or '').strip()
            
            if raw.node_type == 'P':  # Position node
                pos_id_counter += 1
            
            # Skip ROOT (tlevel=1)
            if raw.tlevel == 1:
                continue
            
            # Toggle in_pl_subtree at tlevel=2 Position nodes
            if raw.tlevel == 2 and node_type == NODE_TYPE_POSITION:
                if group_or_account.startswith(PL_CONTAINER_NAME_PREFIX):
                    in_pl_subtree = True
                    continue  # skip the container node itself
                else:
                    in_pl_subtree = False
                    continue
            
            if not in_pl_subtree:
                continue
            
            # Build FINSVER record per node type
            if node_type == NODE_TYPE_POSITION:
                count += 1
                d_seq += 1
                # Position node = subtotal cua cac Account children PHIA TREN
                # (trong tree DFS order). De Position hien NGAY SAU children:
                # gan d_seq theo traversal order, KHONG fill bottom-up sau.
                self._finsver_nodes.append(_FinSverRecord(
                    group=group_or_account,
                    text=raw.text or group_or_account,
                    racct='',
                    txt50='',
                    node_type=NODE_TYPE_POSITION,
                    index=count,
                    d_seq=d_seq,
                    tlevel=raw.tlevel,
                    pos_id=raw.pos_id or 0,
                ))
            elif node_type == NODE_TYPE_ACCOUNT:
                # Account interval - co the la single account hoac range
                # ABAP: TYPE='A' co RACCT_FROM, RACCT_TO -> expand thanh
                # tat ca G/L accounts thuc te co data trong khoang nay
                racct_from = (raw.racct or '').strip()
                racct_to = (raw.racct_to or '').strip()
                if not racct_from:
                    continue
                
                # Lay tat ca G/L accounts thuc te (tu co_records) nam trong
                # khoang [racct_from, racct_to]. Neu khong co racct_to thi
                # khoang la single point (chi racct_from).
                if racct_to and racct_to != racct_from:
                    # Range interval -> expand
                    matching_accounts = sorted({
                        k for k in self.co_data_kstars
                        if racct_from <= k <= racct_to
                    })
                    # Fallback: neu khong co data nao match nhung racct_from
                    # van phai hien (de match SAP behavior keep node trong)
                    if not matching_accounts:
                        matching_accounts = [racct_from]
                else:
                    # Single account (no range)
                    matching_accounts = [racct_from]
                
                # Append 1 FINSVER node per individual G/L account
                for acc in matching_accounts:
                    if acc == last_racct:
                        continue
                    count += 1
                    d_seq += 1
                    self._finsver_nodes.append(_FinSverRecord(
                        group='',
                        text='',
                        racct=acc,
                        txt50=self.skat_texts.get(acc, ''),
                        node_type=NODE_TYPE_ACCOUNT,
                        index=count,
                        d_seq=d_seq,
                        tlevel=raw.tlevel,
                    ))
                    last_racct = acc
            elif node_type == NODE_TYPE_GL:
                racct = (raw.racct or '').strip()
                if not racct or racct == last_racct:
                    continue
                count += 1
                d_seq += 1
                self._finsver_nodes.append(_FinSverRecord(
                    group='',
                    text='',
                    racct=racct,
                    txt50=self.skat_texts.get(racct, ''),
                    node_type=NODE_TYPE_GL,
                    index=count,
                    d_seq=d_seq,
                    tlevel=raw.tlevel,
                ))
            
            prev_tlevel = raw.tlevel
        
        # Note: KHONG can _fill_position_d_seq() nua vi Position nodes da duoc
        # gan d_seq ngay trong vong lap, theo dung traversal order cua tree.
        # Voi DFS order: Account children (sau Position parent neu top-down)
        # hoac Position con duoc list NGAY SAU children no (bottom-up if FAGL_011ZC
        # sap xep theo subtotal-after-detail).
    
    @staticmethod
    def _normalize_node_type(raw: FSNodeInfo) -> str:
        """Convert core's node_type constants to mirror ABAP semantics."""
        # core.py: NODE_TYPE_ROOT='R', POSITION='P', ACCOUNT_INTERVAL='A', GL_ACCOUNT='G'
        # We mirror P / A / G directly. ROOT is skipped at tlevel=1.
        from reports.core import (
            NODE_TYPE_POSITION as CORE_P,
            NODE_TYPE_ACCOUNT_INTERVAL as CORE_A,
            NODE_TYPE_GL_ACCOUNT as CORE_G,
        )
        if raw.node_type == CORE_P:
            return NODE_TYPE_POSITION
        if raw.node_type == CORE_A:
            return NODE_TYPE_ACCOUNT
        if raw.node_type == CORE_G:
            return NODE_TYPE_GL
        return ''
    
    # -------------------------------------------------------------------------
    # Step 2: Aggregate matrix
    # -------------------------------------------------------------------------
    
    def _aggregate_matrix(self):
        """
        Fill self._matrix[(kostl, d_seq)] = amount.
        
        Tuong duong ABAP EDIT_DATA_SUB_RTN: voi moi Cost Center, iterate
        FINSVER tu duoi len, sum amounts cua children vao parent Position.
        
        Logic:
        - Voi moi unique KOSTL (truncated):
            - Sort FINSVER theo INDEX DESC (ABAP: BY INDEX DESCENDING)
            - Iterate, maintain buffer cua (amount, tlevel)
            - Khi gap A/G: tim amount tu co_data[(kostl, racct)] -> append to buffer
            - Khi gap P: sum tat ca buffer items co tlevel > Position.tlevel
                -> append result vao matrix[(kostl, d_seq)]
        """
        # Build lookup: (kostl_truncated, kstar) -> amount
        co_lookup: dict[tuple[str, str], Decimal] = {}
        for r in self.co_data:
            key = (r.kostl, r.kstar)
            co_lookup[key] = co_lookup.get(key, Decimal('0')) + r.amount
        
        # Iterate moi Cost Center
        kostl_set = sorted(self.cost_center_texts.keys())
        
        # FINSVER sorted by INDEX DESCENDING (mirror ABAP)
        finsver_desc = sorted(self._finsver_nodes, key=lambda r: -r.index)
        
        for kostl in kostl_set:
            buffer: list[tuple[Decimal, int]] = []  # (amount, tlevel)
            
            for fin in finsver_desc:
                if fin.node_type in (NODE_TYPE_ACCOUNT, NODE_TYPE_GL):
                    # Lookup CO amount
                    amount = co_lookup.get((kostl, fin.racct), Decimal('0'))
                    if amount == 0:
                        continue
                    self._matrix[(kostl, fin.d_seq)] = amount
                    buffer.append((amount, fin.tlevel))
                    # Cong vao total
                    self._totals[fin.d_seq] = (
                        self._totals.get(fin.d_seq, Decimal('0')) + amount
                    )
                elif fin.node_type == NODE_TYPE_POSITION:
                    # Sum children co tlevel > Position.tlevel
                    pos_sum = Decimal('0')
                    new_buffer = []
                    for amt, lvl in buffer:
                        if lvl > fin.tlevel:
                            pos_sum += amt
                        else:
                            new_buffer.append((amt, lvl))
                    buffer = new_buffer
                    
                    if pos_sum != 0:
                        self._matrix[(kostl, fin.d_seq)] = pos_sum
                        buffer.append((pos_sum, fin.tlevel))
                        self._totals[fin.d_seq] = (
                            self._totals.get(fin.d_seq, Decimal('0')) + pos_sum
                        )
    
    # -------------------------------------------------------------------------
    # Step 3: Delete empty FINSVER nodes
    # -------------------------------------------------------------------------
    
    def _delete_empty_finsver_nodes(self):
        """
        Delete FINSVER nodes ma KHONG co data trong DATA_TAB.
        
        Tuong duong ABAP cuoi EDIT_DATA_RTN:
            DO. READ FINSVER_TAB INDEX WKL-INDEX.
                IF TYPE = 'P': READ DATA_TAB WITH KEY GROUP = ...
                ELSEIF A or G: READ DATA_TAB WITH KEY RACCT = ...
                IF SY-SUBRC <> 0: DELETE FINSVER_TAB.
            ENDDO.
        
        Tuong duong python: 1 FINSVER node "co data" neu ton tai
        matrix[(any_kostl, fin.d_seq)] hoac totals[fin.d_seq] != 0.
        """
        used_d_seqs = set()
        for (_, d_seq), amt in self._matrix.items():
            if amt != 0:
                used_d_seqs.add(d_seq)
        # Also include nodes co total amount != 0
        for d_seq, amt in self._totals.items():
            if amt != 0:
                used_d_seqs.add(d_seq)
        
        self._finsver_nodes = [
            r for r in self._finsver_nodes if r.d_seq in used_d_seqs
        ]
    
    # -------------------------------------------------------------------------
    # Step 4: Build pages (8 columns/page = 7 CC + 1 Total)
    # -------------------------------------------------------------------------
    
    def _build_pages(self) -> list[ExpensePage]:
        """
        Split Cost Centers into pages of (COLUMNS_PER_PAGE - 1) = 7,
        + 1 cot Total o cuoi moi page.
        
        Per ABAP WRITE_REPORT_RTN:
            WKL-COL_END   = SY-INDEX * CON-LMAX.   " 8
            WKL-COL_START = WKL-COL_END - 7.       " start = end - 7
            ...
            IF (CSKT_TAB at this idx exists): show KOSTL
            ELSE:  KOSTL8 = SPACE, KTEXT8 = 'Total'  " column 8 = Total
        
        Vay moi page co toi da 8 cot, cot thu 8 luon la Total.
        Neu so CC <= 7 -> 1 page (7 CC + 1 Total).
        Neu so CC = 8 -> 1 page (7 CC + 1 Total) + 1 page (1 CC + 1 Total) khi
                          khong fit. ABAP loop until WKL-COL_START > WKL-TFILL.
        
        ABAP comment "Number of Internal table CSKT +1" -> WKL-TFILL = N_CC + 1
        de bao gom slot cuoi cho Total. Vay neu N_CC = 7, WKL-TFILL = 8,
        do COL_END * 8 < 8 nen vong dau co COL_START=1, COL_END=8 -> CHECK 
        WKL-COL_START > WKL-TFILL fail neu COL_START=9 -> exit. Vay 7 CC = 1 page.
        Neu N_CC = 8, WKL-TFILL = 9, vong 1: COL_START=1..7+slot8=Total -> 7 CC + Total.
                                     vong 2: COL_START=9 > WKL-TFILL=9 -> exit.
                                     -> CC thu 8 KHONG hien thi??
        
        Doc lai ABAP ky hon: DO CON-LMAX TIMES (= 8 lan):
            READ CSKT_TAB INDEX WKL-COL_IDX.
            IF SY-SUBRC <> 0:
                KOSTL8 = SPACE, KTEXT8 = 'Total'
                EXIT.  " thoat khoi DO 8 TIMES
        
        Vay neu read fail (CC index > N_CC), set KOSTL = '' + KTEXT='Total' va EXIT.
        Cot cuoi cua page la Total chi khi read fail. Neu read thanh cong 8 lan
        thi 8 CC hien thi, KHONG co cot Total.
        
        => Refine logic: trong moi page co (up to 8 CC) HOAC (N CC < 8 + 1 Total).
        
        Final logic:
        - Mỗi page co toi da COLUMNS_PER_PAGE (8) slot CC.
        - Neu page chua HET CC (con CC tiep theo o page sau), 8 slot deu la CC.
        - Neu page co N CC < 8 (CC cuoi), slot N+1 = Total, slot N+2..8 = empty.
        - Page tiep theo neu (col_start = 8*k+1) > N_CC -> dung.
        """
        kostl_list = sorted(self.cost_center_texts.keys())
        n_cc = len(kostl_list)
        
        if n_cc == 0:
            return []
        
        # FINSVER nodes sorted by d_seq ASC (display order)
        finsver_sorted = sorted(self._finsver_nodes, key=lambda r: r.d_seq)
        
        pages: list[ExpensePage] = []
        page_num = 0
        col_idx = 0  # 0-indexed into kostl_list
        
        while col_idx < n_cc:
            page_num += 1
            columns: list[CostCenterColumn] = []
            total_added = False
            
            # Fill up to COLUMNS_PER_PAGE (=8) slots
            # Logic theo ABAP WRITE_REPORT_RTN:
            #   DO CON-LMAX TIMES.  " 8 lan
            #     READ CSKT_TAB INDEX col_idx.
            #     IF SY-SUBRC <> 0: KOSTL8 = '', KTEXT8 = 'Total', EXIT.
            #   ENDDO.
            # → Slot dau tien vuot N_CC se la cot Total. Cac slot sau no
            #   khong duoc fill (EXIT khoi DO loop).
            for slot in range(COLUMNS_PER_PAGE):
                cc_pos = col_idx + slot
                if cc_pos < n_cc:
                    kostl = kostl_list[cc_pos]
                    columns.append(CostCenterColumn(
                        kostl=kostl,
                        ktext=self.cost_center_texts.get(kostl, ''),
                        is_total=False,
                        is_empty=False,
                    ))
                elif not total_added:
                    # Slot dau tien sau N_CC -> cot Total (chi xuat hien o page cuoi)
                    columns.append(CostCenterColumn(
                        kostl='',
                        ktext=TOTAL_COLUMN_LABEL,
                        is_total=True,
                        is_empty=False,
                    ))
                    total_added = True
                    # ABAP EXIT khoi DO loop sau khi set Total -> break luon
                    break
            
            # Note: khong cac slot empty placeholder - neu N_CC < 8 va Total
            # da set, cac slot 9+ KHONG xuat hien (matrix table tu nhien rong hon).
            
            # Build rows voi cells
            rows: list[ExpenseRow] = []
            for fin in finsver_sorted:
                cells: list[ExpenseCell] = []
                row_has_data = False
                
                for col in columns:
                    if col.is_empty:
                        cells.append(ExpenseCell(
                            amount=Decimal('0'),
                            is_empty=True,
                        ))
                        continue
                    if col.is_total:
                        amt = self._totals.get(fin.d_seq, Decimal('0'))
                        cells.append(ExpenseCell(
                            amount=amt, is_total=True,
                        ))
                    else:  # regular cost center
                        amt = self._matrix.get(
                            (col.kostl, fin.d_seq), Decimal('0')
                        )
                        cells.append(ExpenseCell(amount=amt))
                    if amt != 0:
                        row_has_data = True
                
                # Show row neu Position (always) hoac co data
                if fin.node_type == NODE_TYPE_POSITION or row_has_data:
                    code = (fin.group if fin.node_type == NODE_TYPE_POSITION
                            else fin.racct)
                    text = (fin.text if fin.node_type == NODE_TYPE_POSITION
                            else fin.txt50)
                    rows.append(ExpenseRow(
                        code=code,
                        text=text,
                        node_type=fin.node_type,
                        tlevel=fin.tlevel,
                        d_seq=fin.d_seq,
                        cells=cells,
                    ))
            
            pages.append(ExpensePage(
                page_number=page_num,
                columns=columns,
                rows=rows,
            ))
            
            col_idx += COLUMNS_PER_PAGE
            if col_idx >= n_cc:
                break
        
        return pages


# =============================================================================
# REPORT
# =============================================================================

class ExpenseDetailReport(BaseReport[ExpenseDetailParams, ExpenseDetailData]):
    name = 'Expense Detail List (CCA)'
    program_id = 'ZRFV0010'
    
    def __init__(
        self, params, renderer, user_context,
        fiscal_calendar_cls=JapaneseFiscalCalendar,
    ):
        super().__init__(params=params, renderer=renderer)
        self.user_context = user_context
        self.fiscal_calendar_cls = fiscal_calendar_cls
        self._fiscal_period_to: FiscalPeriod | None = None
        self._company_info: CompanyInfo | None = None
    
    def validate(self):
        p = self.params
        if not 1 <= p.monat_from <= 12:
            raise ValidationError(
                'monat_from',
                f'Period From phai tu 1-12, nhan: {p.monat_from}',
            )
        if not 1 <= p.monat_to <= 12:
            raise ValidationError(
                'monat_to',
                f'Period To phai tu 1-12, nhan: {p.monat_to}',
            )
        if p.monat_to < p.monat_from:
            raise ValidationError(
                'monat_to', 'Period To phai >= Period From',
            )
        if not 1 <= p.kolen <= 6:
            raise ValidationError(
                'kolen', f'Summary digit phai tu 1-6, nhan: {p.kolen}',
            )
        if p.output_mode not in (
            OUTPUT_MODE_TOTAL, OUTPUT_MODE_EXTERNAL, OUTPUT_MODE_INTERNAL,
        ):
            raise ValidationError(
                'output_mode', f'Output mode khong hop le: {p.output_mode}',
            )
        
        # Period text (mirror ABAP KOTEI_GET_RTN)
        if p.monat_from == p.monat_to:
            period_label = (
                f'Fiscal Year {p.gjahr}  Period {p.monat_from:02d}'
            )
            period_label_short = (
                f'{MONTH_NAMES_EN.get(self._calendar_month(p), p.monat_from)} '
                f'{self._calendar_year(p)}'
            )
        else:
            period_label = (
                f'Fiscal Year {p.gjahr}  Period '
                f'{p.monat_from:02d}-{p.monat_to:02d}'
            )
            period_label_short = (
                f'{MONTH_NAMES_EN.get(self._calendar_month_from(p), p.monat_from)} '
                f'- '
                f'{MONTH_NAMES_EN.get(self._calendar_month(p), p.monat_to)} '
                f'{self._calendar_year(p)}'
            )
        
        # Last day of period_to -> dung cho CSKT DATBI filter
        self._fiscal_period_to = self.fiscal_calendar_cls.to_fiscal_period(
            year=self._calendar_year(p),
            month=self._calendar_month(p),
        )
        
        output_mode_label = {
            OUTPUT_MODE_TOTAL:    'Total (External Postings + Internal Postings)',
            OUTPUT_MODE_EXTERNAL: 'External Postings',
            OUTPUT_MODE_INTERNAL: 'Internal Postings',
        }[p.output_mode]
        
        self.context.metadata = {
            'period_label': period_label,
            'period_label_short': period_label_short,
            'output_mode_label': output_mode_label,
            'print_date': date.today().strftime('%Y/%m/%d'),
            'last_day': self._fiscal_period_to.last_day,
        }
    
    def _calendar_month(self, p: ExpenseDetailParams) -> int:
        """Convert fiscal period_to -> calendar month."""
        # Period 1 = April, ... Period 12 = March (next year)
        m = ((self.fiscal_calendar_cls.fiscal_start_month - 1 + p.monat_to)
             % 12) + 1
        return m
    
    def _calendar_month_from(self, p: ExpenseDetailParams) -> int:
        m = ((self.fiscal_calendar_cls.fiscal_start_month - 1 + p.monat_from)
             % 12) + 1
        return m
    
    def _calendar_year(self, p: ExpenseDetailParams) -> int:
        """Calendar year cua period_to."""
        m = self._calendar_month(p)
        # Neu calendar month >= fiscal_start_month: calendar year = fiscal year
        # Vd: FY2026 P01 -> April 2026, FY2026 P12 -> March 2027
        if m >= self.fiscal_calendar_cls.fiscal_start_month:
            return p.gjahr
        else:
            return p.gjahr + 1
    
    def fetch_data(self):
        from reports.sap_client import (
            SAPClient,
            get_onrks_data, get_cosp_data, get_coss_data,
            get_cskt_data, get_ska1_bilkt,
        )
        from reports.core import T011Service, SKATService
        
        p = self.params
        
        with SAPClient() as sap:
            # Company info
            self._company_info = CompanyInfoService.get(sap, p.bukrs)
            self.context.metadata['company'] = self._company_info
            
            # ONRKS: lay (OBJNR, KOSTL) - V010 convention KOKRS = BUKRS
            onrks_rows = get_onrks_data(
                sap=sap,
                kokrs=p.bukrs,
                kostl_from=p.kostl_from,
                kostl_to=p.kostl_to,
            )
            
            # Map OBJNR -> KOSTL
            objnr_to_kostl: dict[str, str] = {}
            for r in onrks_rows:
                objnr = r.get('OBJNR', '').strip()
                kostl = r.get('KOSTL', '').strip()
                if objnr and kostl:
                    objnr_to_kostl[objnr] = kostl
            
            objnr_list = list(objnr_to_kostl.keys())
            
            # COSP + COSS based on output_mode
            cosp_rows: list[dict] = []
            coss_rows: list[dict] = []
            
            if p.output_mode in (OUTPUT_MODE_TOTAL, OUTPUT_MODE_EXTERNAL):
                cosp_rows = get_cosp_data(
                    sap=sap, objnr_list=objnr_list,
                    gjahr=str(p.gjahr),
                    lednr=p.cosp_lednr, wrttp=p.cosp_wrttp,
                    versn=p.cosp_versn, vrgng=p.cosp_vrgng,
                )
            if p.output_mode in (OUTPUT_MODE_TOTAL, OUTPUT_MODE_INTERNAL):
                coss_rows = get_coss_data(
                    sap=sap, objnr_list=objnr_list,
                    gjahr=str(p.gjahr),
                    lednr=p.coss_lednr, wrttp=p.coss_wrttp,
                    versn=p.coss_versn, vrgng=p.coss_vrgng,
                )
            
            # Aggregate CO rows -> _CODataRecord list
            # Step a: sum WKG cua cac period IN [monat_from..monat_to]
            # Step b: truncate KOSTL theo PA-KOLEN
            # Step c: convert KSTAR -> BILKT qua SKA1
            co_records_raw: list[tuple[str, str, Decimal]] = []  # (kostl_raw, kstar, amount)
            
            for src in (cosp_rows, coss_rows):
                for row in src:
                    objnr = row.get('OBJNR', '').strip()
                    kostl = objnr_to_kostl.get(objnr, '')
                    if not kostl:
                        continue
                    kstar = row.get('KSTAR', '').strip()
                    if not kstar:
                        continue
                    
                    # Sum WKG cho cac period in range
                    amt = Decimal('0')
                    for period in range(p.monat_from, p.monat_to + 1):
                        f = f'WKG{period:03d}'
                        amt += row.get(f, Decimal('0'))
                    
                    if amt == 0:
                        continue
                    
                    co_records_raw.append((kostl, kstar, amt))
            
            # Truncate KOSTL theo PA-KOLEN
            # (ABAP: CO_BUF_REC-KOSTL = CO_DATA_REC-KOSTL+(PA-KOLEN) - actually
            #  KOSTL+(0)(PA-KOLEN) which means take first PA-KOLEN chars)
            # Wait, re-read ABAP: CO_BUF_REC-KOSTL = CO_DATA_REC-KOSTL+(PA-KOLEN).
            # In ABAP "+OFFSET(LENGTH)" syntax: CO_DATA_REC-KOSTL+(PA-KOLEN) means
            # starting at offset PA-KOLEN. But assignment to CO_BUF_REC-KOSTL of
            # type KOSTL (10 chars) fills positions 0..length with the rest.
            # Actually we need to look at CSKT_REC code:
            #     CSKT_REC-KOSTL+PA-KOLEN = SPACE.
            # This sets position PA-KOLEN..end = SPACE. So KOSTL keeps first
            # PA-KOLEN chars, rest is blank. -> truncate to first PA-KOLEN chars.
            #
            # And EDIT_DATA_RTN: CO_BUF_REC-KOSTL = CO_DATA_REC-KOSTL+(PA-KOLEN).
            # Hmm "+(PA-KOLEN)" with parens => offset. But that doesn't fit
            # truncation semantics. Looking at the COLLECT call after, it groups
            # by (KOSTL, KSTAR). So we need both sides to have same KOSTL after
            # whatever processing.
            # 
            # CSKT side: CSKT_REC-KOSTL+PA-KOLEN = SPACE
            #   -> keeps KOSTL[0:PA-KOLEN] + blank padding (10-PA-KOLEN spaces).
            # CO side: CO_BUF_REC-KOSTL = CO_DATA_REC-KOSTL+(PA-KOLEN)
            #   -> takes KOSTL starting at offset PA-KOLEN, rest of CO_BUF_REC-KOSTL
            #      left blank. But then COLLECT compares by full KOSTL...
            #
            # This is contradictory unless ABAP "+(PA-KOLEN)" is actually a length
            # specifier in some dialect. Let me check the ABAP doc...
            # In ABAP: variable+offset(length). The syntax `+(var)` could be parsed
            # as offset 0 with length=var? No, syntax is `var+offset(length)`.
            # So `CO_DATA_REC-KOSTL+(PA-KOLEN)` would be offset = PA-KOLEN with
            # no length specified -> until end of variable.
            #
            # However looking at the result needed, both CSKT and CO must produce
            # the SAME key for joining. CSKT truncates to first PA-KOLEN chars
            # (with trailing blanks). CO must also do the same.
            #
            # MY INTERPRETATION: This is likely a bug or unusual ABAP syntax in
            # the original code. The INTENT is clearly truncation (group N digits).
            # I'll implement truncation: first PA-KOLEN chars + trailing spaces
            # padded to 10 chars (to match KOSTL field width).
            
            # Truncate + pad to 10 chars
            co_records: list[_CODataRecord] = []
            for kostl_raw, kstar, amt in co_records_raw:
                kostl_trunc = kostl_raw[:p.kolen].ljust(10)
                co_records.append(_CODataRecord(
                    kostl=kostl_trunc, kstar=kstar, amount=amt,
                ))
            
            # CSKT: cost center texts
            # 
            # SUA BUG (giong ABAP): CHI lay CSKT cho CC co data sau khi process
            # COSP/COSS + truncate KOLEN. KHONG query CSKT cho tat ca CC tu ONRKS.
            # 
            # ABAP logic (SELECT_CSKT_RTN):
            #   LOOP AT CO_DATA_TAB.
            #     AT NEW KOSTL.  " KOSTL da truncated o EDIT_DATA_RTN
            #       APPEND KOSTL_REC TO KOSTL_TAB.
            #     ENDAT.
            #   ENDLOOP.
            #   SELECT ... FROM CSKT FOR ALL ENTRIES IN KOSTL_TAB
            #          WHERE KOSTL = KOSTL_TAB-KOSTL.
            # 
            # Vay query CSKT voi truncated KOSTL truc tiep (CSKT thuong co record
            # summary-level cho mỗi KOLEN digit goc, vd '1AAB00' co CSKT entry
            # rieng KHONG phai chi '1AAB00DP01').
            unique_truncated_kostls = sorted({r.kostl for r in co_records})
            
            datbi_min = self.context.metadata['last_day'].strftime('%Y%m%d')
            
            cskt_rows = get_cskt_data(
                sap=sap,
                kokrs=p.bukrs,
                kostl_list=unique_truncated_kostls,
                datbi_min=datbi_min,
                spras='E',
            )
            
            # Build dict {truncated_kostl: ktext}
            # Sort by KOSTL + DATBI DESC -> keep latest DATBI per KOSTL
            cskt_rows.sort(
                key=lambda r: (r.get('KOSTL', ''), r.get('DATBI', '')),
                reverse=True,
            )
            cost_center_texts: dict[str, str] = {}
            for r in cskt_rows:
                k_raw = r.get('KOSTL', '').strip()
                ktext = r.get('KTEXT', '').strip()
                if not k_raw:
                    continue
                # CSKT record co KOSTL match truncated (cung dang 10-char padded)
                k_padded = k_raw[:p.kolen].ljust(10)
                if k_padded not in cost_center_texts:
                    cost_center_texts[k_padded] = ktext
            
            # Fallback: cac CC trong co_records ma khong tim duoc text trong CSKT
            # -> them vao cost_center_texts voi text rong (de van hien trong matrix)
            for k_trunc in unique_truncated_kostls:
                if k_trunc not in cost_center_texts:
                    cost_center_texts[k_trunc] = ''
            
            log.info(
                f"ZFV0010 CSKT: {len(unique_truncated_kostls)} unique CC voi data, "
                f"{len([v for v in cost_center_texts.values() if v])} co text tu CSKT"
            )
            
            # SKA1: convert KSTAR -> BILKT
            unique_kstars = list({r.kstar for r in co_records})
            kstar_to_bilkt = get_ska1_bilkt(
                sap=sap, ktopl=p.ktopl, saknr_list=unique_kstars,
            )
            
            # Apply BILKT conversion (giu KSTAR neu BILKT empty)
            for rec in co_records:
                bilkt = kstar_to_bilkt.get(rec.kstar, '')
                if bilkt:
                    rec.kstar = bilkt
            
            # FS Version tree
            fs_service = FSVersionService(p.versn)
            tree = fs_service.load_tree(sap)
            
            # SKAT texts cho display G/L Account names
            ktopl_for_skat = T011Service.get_chart_of_accounts(sap, p.versn) or p.ktopl
            # Collect all accounts in tree (from intervals)
            accounts_in_tree: set[str] = set()
            for node in tree.nodes:
                if node.racct:
                    accounts_in_tree.add(node.racct)
                if node.racct_to:
                    accounts_in_tree.add(node.racct_to)
            # Also include BILKTs sau khi convert
            for rec in co_records:
                if rec.kstar:
                    accounts_in_tree.add(rec.kstar)
            
            skat_texts = SKATService.get_account_texts(
                sap_client=sap,
                ktopl=ktopl_for_skat,
                accounts=list(accounts_in_tree),
                spras='E',
            )
        
        return tree, co_records, cost_center_texts, skat_texts
    
    def process_data(self, raw_data):
        tree, co_records, cost_center_texts, skat_texts = raw_data
        meta = self.context.metadata
        
        aggregator = ExpenseDetailAggregator(
            params=self.params,
            tree=tree,
            co_data=co_records,
            cost_center_texts=cost_center_texts,
            skat_texts=skat_texts,
        )
        pages = aggregator.aggregate()
        
        return ExpenseDetailData(
            company_code=self._company_info.bukrs,
            company_name=self._company_info.name,
            currency=self._company_info.waers,
            fiscal_year=self.params.gjahr,
            period_label=meta['period_label'],
            period_label_short=meta['period_label_short'],
            output_mode_label=meta['output_mode_label'],
            print_date=meta['print_date'] if self.params.print_date_stamp else '',
            pages=pages,
            total_pages=len(pages),
        )


# =============================================================================
# EXCEL RENDERER
# =============================================================================

class ExpenseDetailExcelRenderer(ExcelRendererBase):
    """
    Render Excel: 1 SHEET DUY NHAT, tat ca Cost Centers ngang.
    Format gan giong SAP raw export TSV (header CC code + name, sau do
    rows: Account code + name + amounts).
    """
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        
        data: ExpenseDetailData = context.data
        
        # Styles
        title_font = Font(bold=True, size=12, name='Tahoma')
        header_font = Font(bold=True, size=9, name='Tahoma')
        info_font = Font(size=10, name='Tahoma')
        default_font = Font(size=9, name='Courier New')
        position_font_l3 = Font(bold=True, size=10, name='Tahoma', color='FFFFFF')
        position_font_l4 = Font(bold=True, size=9, name='Tahoma', color='0C2340')
        position_font_l5 = Font(bold=True, size=9, name='Tahoma', color='1F3864')
        
        thin = Side(border_style='thin', color='808080')
        cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        
        header_fill = PatternFill('solid', fgColor='DBE5F1')
        pos_fill_l3 = PatternFill('solid', fgColor='1F3864')   # grand total navy
        pos_fill_l4 = PatternFill('solid', fgColor='93B9E0')   # major subtotal blue
        pos_fill_l5 = PatternFill('solid', fgColor='D6E4F5')   # minor subtotal light blue
        
        if not data.pages:
            ws = workbook.create_sheet(title='No Data')
            ws['A1'] = 'No data found for the selected criteria.'
            ws['A1'].font = title_font
            return
        
        # Tao 1 sheet duy nhat
        ws = workbook.create_sheet(title='Expense Detail (CCA)')
        
        # Build full column list (gop tat ca columns tu pages, KHONG bao gom cot Total)
        all_columns: list[CostCenterColumn] = []
        for page in data.pages:
            for col in page.columns:
                if not col.is_total and not col.is_empty and col.kostl:
                    all_columns.append(col)
        
        # Build full row list (cac rows giong nhau o moi page, lay tu page 0
        # roi merge cells tu cac pages khac de co full amount cho moi CC)
        # rows tu data.pages[0].rows da co d_seq + node_type + code + text + tlevel
        rows_template = data.pages[0].rows
        n_rows = len(rows_template)
        
        # Build map: (row_d_seq, kostl) -> amount tu tat ca pages
        cell_map: dict[tuple[int, str], Decimal] = {}
        for page in data.pages:
            for row in page.rows:
                for col_idx, cell in enumerate(row.cells):
                    col = page.columns[col_idx]
                    if col.is_total or col.is_empty or not col.kostl:
                        continue
                    if not cell.is_empty and cell.amount != 0:
                        cell_map[(row.d_seq, col.kostl)] = cell.amount
        
        # Title block (rows 1-5)
        ws['A1'] = 'Expense detail list (CCA)'
        ws['A1'].font = title_font
        ws['A1'].alignment = Alignment(horizontal='center')
        last_col_letter = self._col_letter(2 + len(all_columns))
        ws.merge_cells(f'A1:{last_col_letter}1')
        
        ws['A2'] = data.output_mode_label + f' ({data.currency})'
        ws['A2'].font = info_font
        ws['A2'].alignment = Alignment(horizontal='center')
        ws.merge_cells(f'A2:{last_col_letter}2')
        
        ws['A3'] = data.period_label
        ws['A3'].font = info_font
        ws['A3'].alignment = Alignment(horizontal='center')
        ws.merge_cells(f'A3:{last_col_letter}3')
        
        ws['A4'] = f'{data.company_code}  {data.company_name}'
        ws['A4'].font = info_font
        
        if data.print_date:
            ws['A5'] = f'Print: {data.print_date}'
            ws['A5'].font = Font(size=8, italic=True, color='808080', name='Tahoma')
        
        # Header rows (rows 7 + 8)
        header_row_1 = 7    # CC codes
        header_row_2 = 8    # CC names
        
        ws.cell(row=header_row_1, column=1, value='Code')
        ws.cell(row=header_row_1, column=2, value='Cost Element')
        ws.cell(row=header_row_2, column=1, value='')
        ws.cell(row=header_row_2, column=2, value='')
        
        for c_idx, col in enumerate(all_columns, start=3):
            # Row 1: CC code
            cell_code = ws.cell(row=header_row_1, column=c_idx, value=col.kostl.strip())
            cell_code.font = header_font
            cell_code.fill = header_fill
            cell_code.alignment = Alignment(horizontal='center')
            cell_code.border = cell_border
            
            # Row 2: CC name
            cell_name = ws.cell(row=header_row_2, column=c_idx, value=col.ktext)
            cell_name.font = header_font
            cell_name.fill = header_fill
            cell_name.alignment = Alignment(horizontal='center', wrap_text=True)
            cell_name.border = cell_border
        
        # Style col 1-2 header
        for col in (1, 2):
            for r in (header_row_1, header_row_2):
                c = ws.cell(row=r, column=col)
                c.font = header_font
                c.fill = header_fill
                c.alignment = Alignment(horizontal='center')
                c.border = cell_border
        
        # Data rows
        data_start_row = header_row_2 + 1
        for r_offset, row in enumerate(rows_template):
            r_idx = data_start_row + r_offset
            is_position = (row.node_type == NODE_TYPE_POSITION)
            
            # Code + Cost Element
            cell_code = ws.cell(row=r_idx, column=1, value=row.code)
            cell_text = ws.cell(row=r_idx, column=2, value=row.text)
            
            # Amounts moi CC
            for c_idx, col in enumerate(all_columns, start=3):
                amount = cell_map.get((row.d_seq, col.kostl))
                if amount is None or amount == 0:
                    c = ws.cell(row=r_idx, column=c_idx, value=None)
                else:
                    c = ws.cell(row=r_idx, column=c_idx, value=float(amount))
                    c.number_format = '#,##0.00;-#,##0.00;'
                c.alignment = Alignment(horizontal='right')
                c.border = cell_border
            
            # Style theo node_type + tlevel
            if is_position:
                if row.tlevel == 3:
                    fill = pos_fill_l3
                    font_p = position_font_l3
                elif row.tlevel == 4:
                    fill = pos_fill_l4
                    font_p = position_font_l4
                else:  # tlevel >= 5
                    fill = pos_fill_l5
                    font_p = position_font_l5
                
                for c_idx in range(1, 3 + len(all_columns)):
                    c = ws.cell(row=r_idx, column=c_idx)
                    c.fill = fill
                    c.font = font_p
                    c.border = cell_border
            else:
                # Account rows: alternate stripe (light gray every other row)
                if r_offset % 2 == 1:
                    stripe_fill = PatternFill('solid', fgColor='F4F4F4')
                    for c_idx in range(1, 3 + len(all_columns)):
                        c = ws.cell(row=r_idx, column=c_idx)
                        c.fill = stripe_fill
                
                for c_idx in (1, 2):
                    c = ws.cell(row=r_idx, column=c_idx)
                    c.font = default_font
                    c.border = cell_border
            
            # Indent text col theo tlevel
            indent_level = max(0, row.tlevel - 3)
            cell_text.alignment = Alignment(
                indent=indent_level, horizontal='left',
                vertical='center', wrap_text=True,
            )
        
        # Column widths
        ws.column_dimensions['A'].width = 12      # Code
        ws.column_dimensions['B'].width = 38      # Cost Element name
        for c_idx in range(3, 3 + len(all_columns)):
            ws.column_dimensions[self._col_letter(c_idx)].width = 14
        
        # Freeze panes: lock 2 header rows + 2 left cols
        # Freeze tai cell (data_start_row, 3) -> dong/cot truoc do se freeze
        ws.freeze_panes = ws.cell(row=data_start_row, column=3)
    
    @staticmethod
    def _col_letter(col_idx: int) -> str:
        """Convert column index (1-based) to Excel letter, supports AA, AB, ..."""
        letters = ''
        while col_idx > 0:
            col_idx, rem = divmod(col_idx - 1, 26)
            letters = chr(65 + rem) + letters
        return letters
