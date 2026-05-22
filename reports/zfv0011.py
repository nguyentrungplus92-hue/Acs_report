"""
=============================================================================
  ZFV0011 - Expense Detail List (PCA)
  (Port tu ABAP ZRFV0011)
=============================================================================

Bao cao chi phi chi tiet theo Profit Center x G/L Account (Group Account).
Layout MA TRAN:
  - Cot: Profit Centers (max 8/page) + cot Total (page cuoi)
  - Dong: FINSVER tree nodes (Positions + Account Intervals + G/L Accounts)
    chi giu subtree duoi container '4XXX-9XXX' (P&L only)

Data flow:
  1. GLPCT (EC-PCA: Totals Table): lay RPRCTR, RACCT, HSL01..HSL12
     - Filter: RLDNR='8A', RVERS='000', RYEAR=PA-GJAHR, RPMAX='016', KOKRS=BUKRS
     - Sum HSLxx cho cac period IN PA-MONAT
  2. SKA1: convert RACCT (G/L Account) -> BILKT (Group Account)
  3. CEPCT: Profit Center texts (KTEXT) - filter DATBI >= last_day
  4. PA-PRLEN truncate: PRCTR[:N] -> gom nhom theo N digit dau (default 5)
  5. FS Version: load tree, filter subtree '4XXX-9XXX'
  6. Aggregate amount cho moi (PRCTR x FINSVER node), bottom-up

Khac biet vs ZFV0011 (PCA):
  - GLPCT (1 table) thay vi COSP+COSS+ONRKS
  - CEPCT thay vi CSKT
  - PRCTR thay vi PRCTR (Profit Center thay Profit Center)
  - PA-PRLEN max=5 (Profit Center), khong dung PA-KOLEN nhu CCA
  - Khong co Ledger/Currency Type tach roi (GLPCT da include luon)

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

# Max 8 Profit Centers per page (theo ABAP CON-LMAX = 8)
# Layout SAP goc: 8 CC/page, KHONG co cot Total (mac du ABAP code co setup PRCTR8='Total'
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

# Default values cho GLPCT query (PA-RLDNR, RRCTY, RVERS, RPMAX)
DEFAULT_GLPCT_RLDNR = '8A'     # PA-RLDNR (Ledger, 8A = Profit Center)
DEFAULT_GLPCT_RRCTY = '0'      # PA-RRCTY (Record Type, 0 = Actual)
DEFAULT_GLPCT_RVERS = '000'    # PA-RVERS (Version)
DEFAULT_GLPCT_RPMAX = '016'    # PA-RPMAX (Period)
DEFAULT_GLPCT_HOART_FROM = '01'  # PA-HOART-LOW
DEFAULT_GLPCT_HOART_TO = '99'    # PA-HOART-HIGH

# Output mode khong co o PCA (GLPCT chi co 1 source). Giu constant cho compat.
OUTPUT_MODE_TOTAL = 'total'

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
    prctr_from: str = ''     # PA-PRCTR-LOW
    prctr_to: str = ''       # PA-PRCTR-HIGH
    prlen: int = 5           # PA-PRLEN: summary digit (1-5)
    versn: str = DEFAULT_VERSN
    # output_mode khong co o PCA (GLPCT chi co 1 source thay vi COSP+COSS)
    # Giu field cho compatibility voi BaseReport pattern, set default Total.
    output_mode: str = OUTPUT_MODE_TOTAL
    print_date_stamp: bool = False
    ktopl: str = DEFAULT_KTOPL
    # GLPCT filter (PA-RLDNR, RRCTY, RVERS, RPMAX, HOART)
    glpct_rldnr: str = '8A'     # PA-RLDNR (Ledger, default 8A = Profit Center)
    glpct_rrcty: str = '0'      # PA-RRCTY (Record Type, default 0 = Actual)
    glpct_rvers: str = '000'    # PA-RVERS (Version)
    glpct_rpmax: str = '016'    # PA-RPMAX (Period total entry, default 016)
    glpct_hoart_from: str = '01'  # PA-HOART-LOW (Type of origin)
    glpct_hoart_to: str = '99'    # PA-HOART-HIGH


class UserContext(TypedDict, total=False):
    username: str
    display_name: str
    is_admin: bool
    allowed_business_areas: list[str]


# =============================================================================
# DOMAIN DATACLASSES
# =============================================================================

@dataclass
class ProfitCenterColumn:
    """1 cot Profit Center (hoac cot Total) trong matrix."""
    prctr: str          # truncated theo PA-PRLEN, hoac '' neu la cot Total
    ktext: str          # Profit Center name, hoac 'Total' neu la cot Total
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
    """1 page voi max COLUMNS_PER_PAGE-1 Profit Centers + 1 cot Total."""
    page_number: int
    columns: list[ProfitCenterColumn]   # length = COLUMNS_PER_PAGE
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
    prctr_from = forms.CharField(
        label='Profit Center From', max_length=10,
        required=False,
    )
    prctr_to = forms.CharField(
        label='Profit Center To', max_length=10,
        required=False,
    )
    prlen = forms.IntegerField(
        label='Summary digit of Profit Center',
        min_value=1, max_value=5,
        initial=5, required=True,
        help_text='Truncate Profit Center theo N digit dau (1-5)',
    )
    versn = forms.CharField(
        label='Financial Statement Version',
        max_length=4, initial=DEFAULT_VERSN, required=True,
    )
    print_date_stamp = forms.BooleanField(
        label='Print date stamp', required=False, initial=False,
    )
    ktopl = forms.CharField(
        label='Chart of Accounts', max_length=4,
        initial=DEFAULT_KTOPL, required=True,
    )
    # GLPCT advanced filters (defaults theo ABAP ZRFV0011)
    glpct_rldnr = forms.CharField(label='Ledger', max_length=2,
        initial='8A', required=True,
        help_text='Default: 8A (Profit Center Ledger)')
    glpct_rrcty = forms.CharField(label='Record Type', max_length=1,
        initial='0', required=True,
        help_text='Default: 0 (Actual)')
    glpct_rvers = forms.CharField(label='Version', max_length=3,
        initial='000', required=True)
    glpct_rpmax = forms.CharField(label='Period', max_length=3,
        initial='016', required=True,
        help_text='Default: 016 (Year-end balance)')
    glpct_hoart_from = forms.CharField(label='Type of Origin From',
        max_length=2, initial='01', required=True,
        help_text='Default: 01-99 (all types)')
    glpct_hoart_to = forms.CharField(label='Type of Origin To',
        max_length=2, initial='99', required=True)
    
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
    """Aggregated CO record: (PRCTR truncated, KSTAR or BILKT) -> amount."""
    prctr: str          # truncated by PA-PRLEN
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
    Aggregate CO data theo Profit Center x FS Version node.
    
    Tuong duong ABAP EDIT_DATA_RTN + NODE_READ_RTN + WRITE_REPORT_RTN.
    """
    
    def __init__(
        self,
        params: ExpenseDetailParams,
        tree: FSVersionTree,
        co_data: list[_CODataRecord],
        profit_center_texts: dict[str, str],   # {prctr_truncated: ktext}
        skat_texts: dict[str, str],          # {saknr: txt50}
    ):
        self.params = params
        self.tree = tree
        self.co_data = co_data
        self.profit_center_texts = profit_center_texts
        self.skat_texts = skat_texts
        
        # Set unique KSTARs co data (sau BILKT conversion) - dung de
        # expand FS Version interval [racct_from, racct_to] thanh individual
        # G/L accounts. Theo logic ABAP SELECT_FINSVER_RTN.
        self.co_data_kstars: set[str] = {r.kstar for r in co_data if r.kstar}
        
        # Built during aggregate()
        self._finsver_nodes: list[_FinSverRecord] = []
        # data[(prctr_truncated, d_seq)] = amount
        self._matrix: dict[tuple[str, int], Decimal] = {}
        # data_total[d_seq] = total amount across all profit centers
        self._totals: dict[int, Decimal] = {}
    
    def aggregate(self) -> list[ExpensePage]:
        """Main entry - return list of ExpensePage."""
        # Step 1: Build FINSVER from tree (filter subtree '4XXX-9XXX' only)
        self._build_finsver_from_tree()
        
        # Step 2: Aggregate amounts cho moi (PRCTR, FINSVER node)
        # (su dung 'index' field - traversal order - khong dung d_seq)
        self._aggregate_matrix()
        
        # Step 2.5: Reassign d_seq de Position hien SAU Account children
        # (subtotal-after-detail style, giong SAP)
        self._reassign_d_seq_subtotal_after_detail()
        
        # Step 3: Delete FINSVER nodes khong co data (ABAP "Deletion of unnecessary data")
        self._delete_empty_finsver_nodes()
        
        n_pos = sum(1 for r in self._finsver_nodes if r.node_type == NODE_TYPE_POSITION)
        n_acc = len(self._finsver_nodes) - n_pos
        log.info(f"ZFV0011: {len(self.profit_center_texts)} CC, "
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
        for (prctr, old_seq), amt in self._matrix.items():
            new_matrix[(prctr, old_to_new.get(old_seq, old_seq))] = amt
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
        Fill self._matrix[(prctr, d_seq)] = amount.
        
        Tuong duong ABAP EDIT_DATA_SUB_RTN: voi moi Profit Center, iterate
        FINSVER tu duoi len, sum amounts cua children vao parent Position.
        
        Logic:
        - Voi moi unique PRCTR (truncated):
            - Sort FINSVER theo INDEX DESC (ABAP: BY INDEX DESCENDING)
            - Iterate, maintain buffer cua (amount, tlevel)
            - Khi gap A/G: tim amount tu co_data[(prctr, racct)] -> append to buffer
            - Khi gap P: sum tat ca buffer items co tlevel > Position.tlevel
                -> append result vao matrix[(prctr, d_seq)]
        """
        # Build lookup: (prctr_truncated, kstar) -> amount
        co_lookup: dict[tuple[str, str], Decimal] = {}
        for r in self.co_data:
            key = (r.prctr, r.kstar)
            co_lookup[key] = co_lookup.get(key, Decimal('0')) + r.amount
        
        # Iterate moi Profit Center
        prctr_set = sorted(self.profit_center_texts.keys())
        
        # FINSVER sorted by INDEX DESCENDING (mirror ABAP)
        finsver_desc = sorted(self._finsver_nodes, key=lambda r: -r.index)
        
        for prctr in prctr_set:
            buffer: list[tuple[Decimal, int]] = []  # (amount, tlevel)
            
            for fin in finsver_desc:
                if fin.node_type in (NODE_TYPE_ACCOUNT, NODE_TYPE_GL):
                    # Lookup CO amount
                    amount = co_lookup.get((prctr, fin.racct), Decimal('0'))
                    if amount == 0:
                        continue
                    self._matrix[(prctr, fin.d_seq)] = amount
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
                        self._matrix[(prctr, fin.d_seq)] = pos_sum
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
        Split Profit Centers into pages of (COLUMNS_PER_PAGE - 1) = 7,
        + 1 cot Total o cuoi moi page.
        
        Per ABAP WRITE_REPORT_RTN:
            WKL-COL_END   = SY-INDEX * CON-LMAX.   " 8
            WKL-COL_START = WKL-COL_END - 7.       " start = end - 7
            ...
            IF (CSKT_TAB at this idx exists): show PRCTR
            ELSE:  PRCTR8 = SPACE, KTEXT8 = 'Total'  " column 8 = Total
        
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
                PRCTR8 = SPACE, KTEXT8 = 'Total'
                EXIT.  " thoat khoi DO 8 TIMES
        
        Vay neu read fail (CC index > N_CC), set PRCTR = '' + KTEXT='Total' va EXIT.
        Cot cuoi cua page la Total chi khi read fail. Neu read thanh cong 8 lan
        thi 8 CC hien thi, KHONG co cot Total.
        
        => Refine logic: trong moi page co (up to 8 CC) HOAC (N CC < 8 + 1 Total).
        
        Final logic:
        - Mỗi page co toi da COLUMNS_PER_PAGE (8) slot CC.
        - Neu page chua HET CC (con CC tiep theo o page sau), 8 slot deu la CC.
        - Neu page co N CC < 8 (CC cuoi), slot N+1 = Total, slot N+2..8 = empty.
        - Page tiep theo neu (col_start = 8*k+1) > N_CC -> dung.
        """
        prctr_list = sorted(self.profit_center_texts.keys())
        n_cc = len(prctr_list)
        
        if n_cc == 0:
            return []
        
        # FINSVER nodes sorted by d_seq ASC (display order)
        finsver_sorted = sorted(self._finsver_nodes, key=lambda r: r.d_seq)
        
        pages: list[ExpensePage] = []
        page_num = 0
        col_idx = 0  # 0-indexed into prctr_list
        
        while col_idx < n_cc:
            page_num += 1
            columns: list[ProfitCenterColumn] = []
            total_added = False
            
            # Fill up to COLUMNS_PER_PAGE (=8) slots
            # Logic theo ABAP WRITE_REPORT_RTN:
            #   DO CON-LMAX TIMES.  " 8 lan
            #     READ CSKT_TAB INDEX col_idx.
            #     IF SY-SUBRC <> 0: PRCTR8 = '', KTEXT8 = 'Total', EXIT.
            #   ENDDO.
            # → Slot dau tien vuot N_CC se la cot Total. Cac slot sau no
            #   khong duoc fill (EXIT khoi DO loop).
            for slot in range(COLUMNS_PER_PAGE):
                cc_pos = col_idx + slot
                if cc_pos < n_cc:
                    prctr = prctr_list[cc_pos]
                    columns.append(ProfitCenterColumn(
                        prctr=prctr,
                        ktext=self.profit_center_texts.get(prctr, ''),
                        is_total=False,
                        is_empty=False,
                    ))
                elif not total_added:
                    # Slot dau tien sau N_CC -> cot Total (chi xuat hien o page cuoi)
                    columns.append(ProfitCenterColumn(
                        prctr='',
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
                    else:  # regular profit center
                        amt = self._matrix.get(
                            (col.prctr, fin.d_seq), Decimal('0')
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
    name = 'Expense Detail List (PCA)'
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
        if not 1 <= p.prlen <= 5:
            raise ValidationError(
                'prlen', f'Summary digit phai tu 1-5, nhan: {p.prlen}',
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
        
        # Last day of period_to -> dung cho CEPCT DATBI filter
        self._fiscal_period_to = self.fiscal_calendar_cls.to_fiscal_period(
            year=self._calendar_year(p),
            month=self._calendar_month(p),
        )
        
        # PCA chi co 1 source (GLPCT) - khong tach External/Internal nhu CCA
        output_mode_label = 'Total'
        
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
            get_glpct_pca_data, get_cepct_data,
            get_ska1_bilkt,
        )
        from reports.core import T011Service, SKATService
        
        p = self.params
        
        with SAPClient() as sap:
            # Company info
            self._company_info = CompanyInfoService.get(sap, p.bukrs)
            self.context.metadata['company'] = self._company_info
            
            # GLPCT: EC-PCA Totals Table
            # Sum HSL01..HSL12 trong period range [monat_from..monat_to]
            # ABAP: SELECT_GLPCT_RTN
            glpct_rows = get_glpct_pca_data(
                sap=sap,
                kokrs=p.bukrs,
                gjahr=str(p.gjahr),
                monat_from=p.monat_from,
                monat_to=p.monat_to,
                prctr_from=p.prctr_from,
                prctr_to=p.prctr_to,
                rldnr=p.glpct_rldnr,
                rrcty=p.glpct_rrcty,
                rvers=p.glpct_rvers,
                rpmax=p.glpct_rpmax,
                hoart_from=p.glpct_hoart_from,
                hoart_to=p.glpct_hoart_to,
            )
            
            # Build _CODataRecord list voi truncated PRCTR
            # ABAP EDIT_DATA_RTN: CO_BUF_REC-PRCTR = CO_DATA_REC-PRCTR+(PA-PRLEN)
            # -> truncate first PA-PRLEN chars, pad blank de match width 10
            co_records: list[_CODataRecord] = []
            for row in glpct_rows:
                prctr_raw = row['RPRCTR']
                racct = row['RACCT']
                amount = row['AMOUNT']
                if not prctr_raw or not racct or amount == 0:
                    continue
                prctr_trunc = prctr_raw[:p.prlen].ljust(10)
                co_records.append(_CODataRecord(
                    prctr=prctr_trunc, kstar=racct, amount=amount,
                ))
            
            # Aggregate: sum amounts cho cung (PRCTR, RACCT) key
            agg: dict[tuple[str, str], Decimal] = {}
            for rec in co_records:
                key = (rec.prctr, rec.kstar)
                agg[key] = agg.get(key, Decimal('0')) + rec.amount
            
            co_records = [
                _CODataRecord(prctr=k[0], kstar=k[1], amount=v)
                for k, v in agg.items() if v != 0
            ]
            
            log.info(f"ZFV0011 GLPCT: {len(glpct_rows)} raw rows, "
                     f"{len(co_records)} aggregated co_records "
                     f"(after truncate PRLEN={p.prlen})")
            
            # CEPCT: Profit Center texts
            # ABAP SELECT_CEPCT_RTN: chi lay PRCTR co data
            unique_truncated_prctrs = sorted({r.prctr for r in co_records})
            
            datbi_min = self.context.metadata['last_day'].strftime('%Y%m%d')
            
            cepct_rows = get_cepct_data(
                sap=sap,
                kokrs=p.bukrs,
                prctr_list=unique_truncated_prctrs,
                datbi_min=datbi_min,
                spras='E',
            )
            
            # Build dict {truncated_prctr: ktext}
            # Sort by PRCTR + DATBI DESC -> keep latest DATBI per PRCTR
            cepct_rows.sort(
                key=lambda r: (r.get('PRCTR', ''), r.get('DATBI', '')),
                reverse=True,
            )
            profit_center_texts: dict[str, str] = {}
            for r in cepct_rows:
                p_raw = r.get('PRCTR', '').strip()
                ktext = r.get('KTEXT', '').strip()
                if not p_raw:
                    continue
                # CEPCT record co PRCTR match truncated
                p_padded = p_raw[:p.prlen].ljust(10)
                if p_padded not in profit_center_texts:
                    profit_center_texts[p_padded] = ktext
            
            # Fallback: cac PRCTR khong tim duoc text trong CEPCT -> text rong
            for p_trunc in unique_truncated_prctrs:
                if p_trunc not in profit_center_texts:
                    profit_center_texts[p_trunc] = ''
            
            log.info(
                f"ZFV0011 CEPCT: {len(unique_truncated_prctrs)} unique PRCTR co data, "
                f"{len([v for v in profit_center_texts.values() if v])} co text"
            )
            
            # SKA1: convert KSTAR (G/L Account) -> BILKT (Group Account)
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
            accounts_in_tree: set[str] = set()
            for node in tree.nodes:
                if node.racct:
                    accounts_in_tree.add(node.racct)
                if node.racct_to:
                    accounts_in_tree.add(node.racct_to)
            for rec in co_records:
                if rec.kstar:
                    accounts_in_tree.add(rec.kstar)
            
            skat_texts = SKATService.get_account_texts(
                sap_client=sap,
                ktopl=ktopl_for_skat,
                accounts=list(accounts_in_tree),
                spras='E',
            )
        
        return tree, co_records, profit_center_texts, skat_texts
    
    def process_data(self, raw_data):
        tree, co_records, profit_center_texts, skat_texts = raw_data
        meta = self.context.metadata
        
        aggregator = ExpenseDetailAggregator(
            params=self.params,
            tree=tree,
            co_data=co_records,
            profit_center_texts=profit_center_texts,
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
    Render Excel: 1 SHEET DUY NHAT, tat ca Profit Centers ngang.
    Format DON GIAN giong SAP TSV export:
      Row 1: <empty> <empty> AAB00 ACB00 ACJ00 ... (Profit Center codes)
      Row 2: <empty> <empty> DP    PBX   PROJECTOR ... (Profit Center names)
      Row 3+: <Code> <Cost Element text> <amounts...>
    
    Khong co title/banner/colors phuc tap - giong output SAP raw.
    """
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        data: ExpenseDetailData = context.data
        
        if not data.pages:
            ws = workbook.create_sheet(title='No Data')
            ws['A1'] = 'No data found for the selected criteria.'
            return
        
        # Tao 1 sheet duy nhat
        ws = workbook.create_sheet(title='Expense Detail (PCA)')
        
        # Build full column list (gop tat ca columns tu pages, KHONG bao gom cot Total)
        all_columns: list[ProfitCenterColumn] = []
        for page in data.pages:
            for col in page.columns:
                if not col.is_total and not col.is_empty and col.prctr:
                    all_columns.append(col)
        
        # Build full rows tu pages[0] (rows giong nhau o moi page)
        rows_template = data.pages[0].rows
        
        # Build map: (row_d_seq, prctr) -> amount tu tat ca pages
        cell_map: dict[tuple[int, str], Decimal] = {}
        for page in data.pages:
            for row in page.rows:
                for col_idx, cell in enumerate(row.cells):
                    col = page.columns[col_idx]
                    if col.is_total or col.is_empty or not col.prctr:
                        continue
                    if not cell.is_empty and cell.amount != 0:
                        cell_map[(row.d_seq, col.prctr)] = cell.amount
        
        # Row 1: 2 empty cells + Profit Center codes (AAB00, ACB00, ...)
        for c_idx, col in enumerate(all_columns, start=3):
            ws.cell(row=1, column=c_idx, value=col.prctr.strip())
        
        # Row 2: 2 empty cells + Profit Center names (DP, PBX, ...)
        for c_idx, col in enumerate(all_columns, start=3):
            ws.cell(row=2, column=c_idx, value=col.ktext)
        
        # Data rows (row 3 trở đi): Code + Cost Element + amounts
        from openpyxl.styles import Alignment
        
        for r_offset, row in enumerate(rows_template):
            r_idx = 3 + r_offset
            
            # Col A: Code, Col B: Cost Element text
            ws.cell(row=r_idx, column=1, value=row.code)
            cell_text = ws.cell(row=r_idx, column=2, value=row.text)
            
            # Indent text col theo tlevel (giu indent visual cho Position)
            indent_level = max(0, row.tlevel - 3)
            if indent_level > 0:
                cell_text.alignment = Alignment(indent=indent_level)
            
            # Amounts moi PC
            for c_idx, col in enumerate(all_columns, start=3):
                amount = cell_map.get((row.d_seq, col.prctr))
                if amount is None or amount == 0:
                    # Empty cell - khong ghi gi (giong SAP TSV)
                    continue
                c = ws.cell(row=r_idx, column=c_idx, value=float(amount))
                c.number_format = '#,##0.00;-#,##0.00;'
        
        # Column widths cho de doc
        ws.column_dimensions['A'].width = 12      # Code
        ws.column_dimensions['B'].width = 50      # Cost Element name
        for c_idx in range(3, 3 + len(all_columns)):
            ws.column_dimensions[self._col_letter(c_idx)].width = 14
        
        # Freeze panes: lock 2 header rows + 2 left cols
        ws.freeze_panes = ws.cell(row=3, column=3)
    
    @staticmethod
    def _col_letter(col_idx: int) -> str:
        """Convert column index (1-based) to Excel letter, supports AA, AB, ..."""
        letters = ''
        while col_idx > 0:
            col_idx, rem = divmod(col_idx - 1, 26)
            letters = chr(65 + rem) + letters
        return letters
