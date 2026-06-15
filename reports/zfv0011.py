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
    SAPClient,
    T011Service, SKATService,
    ProfitCenterService, BilanzKontoService,
)


log = logging.getLogger(__name__)


# =============================================================================
# CONSTANTS
# =============================================================================

COLUMNS_PER_PAGE = 8
TOTAL_COLUMN_LABEL = 'Total'
DEFAULT_KTOPL = 'PCV'
DEFAULT_VERSN = 'WIN1'
PL_CONTAINER_NAME_PREFIX = '4XXX-9XXX'

DEFAULT_GLPCT_RLDNR = '8A'
DEFAULT_GLPCT_RRCTY = '0'
DEFAULT_GLPCT_RVERS = '000'
DEFAULT_GLPCT_RPMAX = '016'
DEFAULT_GLPCT_HOART_FROM = '01'
DEFAULT_GLPCT_HOART_TO = '99'

OUTPUT_MODE_TOTAL = 'total'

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
    monat_from: int
    monat_to: int
    prctr_from: str = ''
    prctr_to: str = ''
    prlen: int = 5
    versn: str = DEFAULT_VERSN
    output_mode: str = OUTPUT_MODE_TOTAL
    print_date_stamp: bool = False
    ktopl: str = DEFAULT_KTOPL
    glpct_rldnr: str = '8A'
    glpct_rrcty: str = '0'
    glpct_rvers: str = '000'
    glpct_rpmax: str = '016'
    glpct_hoart_from: str = '01'
    glpct_hoart_to: str = '99'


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
    prctr: str
    ktext: str
    is_total: bool = False
    is_empty: bool = False


@dataclass
class ExpenseCell:
    amount: Decimal
    is_total: bool = False
    is_empty: bool = False
    
    @property
    def is_zero(self) -> bool:
        return self.amount == 0
    
    @property
    def formatted(self) -> str:
        if self.is_empty or self.amount == 0:
            return ''
        return f'{float(self.amount):,.2f}'


@dataclass
class ExpenseRow:
    code: str
    text: str
    node_type: str
    tlevel: int
    d_seq: int
    cells: list[ExpenseCell] = field(default_factory=list)
    
    @property
    def indent_level(self) -> int:
        return max(0, self.tlevel - 3)


@dataclass
class ExpensePage:
    page_number: int
    columns: list[ProfitCenterColumn]
    rows: list[ExpenseRow]


@dataclass
class ExpenseDetailData:
    company_code: str
    company_name: str
    currency: str
    fiscal_year: int
    period_label: str
    period_label_short: str
    output_mode_label: str
    print_date: str
    pages: list[ExpensePage] = field(default_factory=list)
    total_pages: int = 0


# =============================================================================
# FORM
# =============================================================================

class ExpenseDetailParamsForm(forms.Form):
    bukrs = forms.CharField(label='Company Code', max_length=4, initial='V010', required=True)
    gjahr = forms.IntegerField(label='Fiscal Year', min_value=1900, max_value=2100,
        initial=date.today().year, required=True)
    monat_from = forms.IntegerField(label='Fiscal Period From', min_value=1, max_value=12,
        initial=date.today().month, required=True)
    monat_to = forms.IntegerField(label='Fiscal Period To', min_value=1, max_value=12,
        initial=date.today().month, required=False,
        help_text='De trong neu chi 1 period')
    prctr_from = forms.CharField(label='Profit Center From', max_length=10, required=False)
    prctr_to = forms.CharField(label='Profit Center To', max_length=10, required=False)
    prlen = forms.IntegerField(label='Summary digit of Profit Center', min_value=1, max_value=5,
        initial=5, required=True, help_text='Truncate Profit Center theo N digit dau (1-5)')
    versn = forms.CharField(label='Financial Statement Version', max_length=4,
        initial=DEFAULT_VERSN, required=True)
    print_date_stamp = forms.BooleanField(label='Print date stamp', required=False, initial=False)
    ktopl = forms.CharField(label='Chart of Accounts', max_length=4,
        initial=DEFAULT_KTOPL, required=True)
    glpct_rldnr = forms.CharField(label='Ledger', max_length=2, initial='8A', required=True,
        help_text='Default: 8A (Profit Center Ledger)')
    glpct_rrcty = forms.CharField(label='Record Type', max_length=1, initial='0', required=True,
        help_text='Default: 0 (Actual)')
    glpct_rvers = forms.CharField(label='Version', max_length=3, initial='000', required=True)
    glpct_rpmax = forms.CharField(label='Period', max_length=3, initial='016', required=True,
        help_text='Default: 016 (Year-end balance)')
    glpct_hoart_from = forms.CharField(label='Type of Origin From', max_length=2,
        initial='01', required=True, help_text='Default: 01-99 (all types)')
    glpct_hoart_to = forms.CharField(label='Type of Origin To', max_length=2,
        initial='99', required=True)
    
    def clean(self):
        cleaned = super().clean()
        if cleaned.get('monat_to') is None:
            cleaned['monat_to'] = cleaned.get('monat_from')
        mf = cleaned.get('monat_from')
        mt = cleaned.get('monat_to')
        if mf is not None and mt is not None and mt < mf:
            raise forms.ValidationError(
                'Fiscal Period To phai >= Fiscal Period From'
            )
        return cleaned


# =============================================================================
# AGGREGATOR (unchanged - no SAP calls)
# =============================================================================

@dataclass
class _CODataRecord:
    prctr: str
    kstar: str
    amount: Decimal


@dataclass
class _FinSverRecord:
    group: str
    text: str
    racct: str
    txt50: str
    node_type: str
    index: int
    d_seq: int
    tlevel: int
    pos_id: int = 0


class ExpenseDetailAggregator:
    
    def __init__(
        self,
        params: ExpenseDetailParams,
        tree: FSVersionTree,
        co_data: list[_CODataRecord],
        profit_center_texts: dict[str, str],
        skat_texts: dict[str, str],
    ):
        self.params = params
        self.tree = tree
        self.co_data = co_data
        self.profit_center_texts = profit_center_texts
        self.skat_texts = skat_texts
        
        self.co_data_kstars: set[str] = {r.kstar for r in co_data if r.kstar}
        
        self._finsver_nodes: list[_FinSverRecord] = []
        self._matrix: dict[tuple[str, int], Decimal] = {}
        self._totals: dict[int, Decimal] = {}
    
    def aggregate(self) -> list[ExpensePage]:
        self._build_finsver_from_tree()
        self._aggregate_matrix()
        self._reassign_d_seq_subtotal_after_detail()
        self._delete_empty_finsver_nodes()
        
        n_pos = sum(1 for r in self._finsver_nodes if r.node_type == NODE_TYPE_POSITION)
        n_acc = len(self._finsver_nodes) - n_pos
        log.info(f"ZFV0011: {len(self.profit_center_texts)} CC, "
                 f"{n_pos} Position nodes, {n_acc} Account nodes")
        
        return self._build_pages()
    
    def _reassign_d_seq_subtotal_after_detail(self):
        nodes_by_index = sorted(self._finsver_nodes, key=lambda r: r.index)
        old_d_seq_by_index = {n.index: n.d_seq for n in nodes_by_index}
        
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
        
        for new_d_seq, node in enumerate(result_order, start=1):
            node.d_seq = new_d_seq
        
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
    
    def _build_finsver_from_tree(self):
        in_pl_subtree = False
        count = 0
        d_seq = 0
        pos_id_counter = 0
        prev_tlevel = 0
        last_racct = ''
        
        for raw in self.tree.nodes:
            node_type = self._normalize_node_type(raw)
            group_or_account = (raw.group or '').strip()
            
            if raw.node_type == 'P':
                pos_id_counter += 1
            
            if raw.tlevel == 1:
                continue
            
            if raw.tlevel == 2 and node_type == NODE_TYPE_POSITION:
                if group_or_account.startswith(PL_CONTAINER_NAME_PREFIX):
                    in_pl_subtree = True
                    continue
                else:
                    in_pl_subtree = False
                    continue
            
            if not in_pl_subtree:
                continue
            
            if node_type == NODE_TYPE_POSITION:
                count += 1
                d_seq += 1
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
                racct_from = (raw.racct or '').strip()
                racct_to = (raw.racct_to or '').strip()
                if not racct_from:
                    continue
                
                if racct_to and racct_to != racct_from:
                    matching_accounts = sorted({
                        k for k in self.co_data_kstars
                        if racct_from <= k <= racct_to
                    })
                    if not matching_accounts:
                        matching_accounts = [racct_from]
                else:
                    matching_accounts = [racct_from]
                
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
    
    @staticmethod
    def _normalize_node_type(raw: FSNodeInfo) -> str:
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
    
    def _aggregate_matrix(self):
        co_lookup: dict[tuple[str, str], Decimal] = {}
        for r in self.co_data:
            key = (r.prctr, r.kstar)
            co_lookup[key] = co_lookup.get(key, Decimal('0')) + r.amount
        
        prctr_set = sorted(self.profit_center_texts.keys())
        
        finsver_desc = sorted(self._finsver_nodes, key=lambda r: -r.index)
        
        for prctr in prctr_set:
            buffer: list[tuple[Decimal, int]] = []
            
            for fin in finsver_desc:
                if fin.node_type in (NODE_TYPE_ACCOUNT, NODE_TYPE_GL):
                    amount = co_lookup.get((prctr, fin.racct), Decimal('0'))
                    if amount == 0:
                        continue
                    self._matrix[(prctr, fin.d_seq)] = amount
                    buffer.append((amount, fin.tlevel))
                    self._totals[fin.d_seq] = (
                        self._totals.get(fin.d_seq, Decimal('0')) + amount
                    )
                elif fin.node_type == NODE_TYPE_POSITION:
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
    
    def _delete_empty_finsver_nodes(self):
        used_d_seqs = set()
        for (_, d_seq), amt in self._matrix.items():
            if amt != 0:
                used_d_seqs.add(d_seq)
        for d_seq, amt in self._totals.items():
            if amt != 0:
                used_d_seqs.add(d_seq)
        
        self._finsver_nodes = [
            r for r in self._finsver_nodes if r.d_seq in used_d_seqs
        ]
    
    def _build_pages(self) -> list[ExpensePage]:
        prctr_list = sorted(self.profit_center_texts.keys())
        n_cc = len(prctr_list)
        
        if n_cc == 0:
            return []
        
        finsver_sorted = sorted(self._finsver_nodes, key=lambda r: r.d_seq)
        
        pages: list[ExpensePage] = []
        page_num = 0
        col_idx = 0
        
        while col_idx < n_cc:
            page_num += 1
            columns: list[ProfitCenterColumn] = []
            total_added = False
            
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
                    columns.append(ProfitCenterColumn(
                        prctr='',
                        ktext=TOTAL_COLUMN_LABEL,
                        is_total=True,
                        is_empty=False,
                    ))
                    total_added = True
                    break
            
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
                    else:
                        amt = self._matrix.get(
                            (col.prctr, fin.d_seq), Decimal('0')
                        )
                        cells.append(ExpenseCell(amount=amt))
                    if amt != 0:
                        row_has_data = True
                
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
        
        self._fiscal_period_to = self.fiscal_calendar_cls.to_fiscal_period(
            year=self._calendar_year(p),
            month=self._calendar_month(p),
        )
        
        output_mode_label = 'Total'
        
        self.context.metadata = {
            'period_label': period_label,
            'period_label_short': period_label_short,
            'output_mode_label': output_mode_label,
            'print_date': date.today().strftime('%Y/%m/%d'),
            'last_day': self._fiscal_period_to.last_day,
        }
    
    def _calendar_month(self, p: ExpenseDetailParams) -> int:
        m = ((self.fiscal_calendar_cls.fiscal_start_month - 1 + p.monat_to)
             % 12) + 1
        return m
    
    def _calendar_month_from(self, p: ExpenseDetailParams) -> int:
        m = ((self.fiscal_calendar_cls.fiscal_start_month - 1 + p.monat_from)
             % 12) + 1
        return m
    
    def _calendar_year(self, p: ExpenseDetailParams) -> int:
        m = self._calendar_month(p)
        if m >= self.fiscal_calendar_cls.fiscal_start_month:
            return p.gjahr
        else:
            return p.gjahr + 1
    
    def fetch_data(self):
        p = self.params
        
        with SAPClient() as sap:
            # Company info
            self._company_info = CompanyInfoService.get(sap, p.bukrs)
            self.context.metadata['company'] = self._company_info
            
            # GLPCT: EC-PCA Totals Table
            # Sum HSL01..HSL12 trong period range [monat_from..monat_to]
            # Returns list[dict] with RPRCTR, RACCT, RHOART, AMOUNT (Decimal)
            glpct_rows = ProfitCenterService.get_pca_summed(
                sap_client=sap,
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
            
            # CEPCT: Profit Center texts (raw rows - dedup logic specific cho ZFV0011
            # vi co truncation theo p.prlen)
            unique_truncated_prctrs = sorted({r.prctr for r in co_records})
            
            datbi_min = self.context.metadata['last_day'].strftime('%Y%m%d')
            
            cepct_rows = ProfitCenterService.get_texts(
                sap_client=sap,
                kokrs=p.bukrs,
                prctr_list=unique_truncated_prctrs,
                datbi_min=datbi_min,
                spras='E',
            )
            
            # Build dict {truncated_prctr: ktext}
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
                p_padded = p_raw[:p.prlen].ljust(10)
                if p_padded not in profit_center_texts:
                    profit_center_texts[p_padded] = ktext
            
            # Fallback
            for p_trunc in unique_truncated_prctrs:
                if p_trunc not in profit_center_texts:
                    profit_center_texts[p_trunc] = ''
            
            log.info(
                f"ZFV0011 CEPCT: {len(unique_truncated_prctrs)} unique PRCTR co data, "
                f"{len([v for v in profit_center_texts.values() if v])} co text"
            )
            
            # SKA1: convert KSTAR (G/L Account) -> BILKT (Group Account)
            unique_kstars = list({r.kstar for r in co_records})
            kstar_to_bilkt = BilanzKontoService.get_bilkt_map(
                sap_client=sap, ktopl=p.ktopl, saknr_list=unique_kstars,
            )
            
            # Apply BILKT conversion
            for rec in co_records:
                bilkt = kstar_to_bilkt.get(rec.kstar, '')
                if bilkt:
                    rec.kstar = bilkt
            
            # FS Version tree
            fs_service = FSVersionService(p.versn)
            tree = fs_service.load_tree(sap)
            
            # SKAT texts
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
# EXCEL RENDERER (unchanged - no SAP calls)
# =============================================================================

class ExpenseDetailExcelRenderer(ExcelRendererBase):
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        data: ExpenseDetailData = context.data
        
        if not data.pages:
            ws = workbook.create_sheet(title='No Data')
            ws['A1'] = 'No data found for the selected criteria.'
            return
        
        ws = workbook.create_sheet(title='Expense Detail (PCA)')
        
        all_columns: list[ProfitCenterColumn] = []
        for page in data.pages:
            for col in page.columns:
                if not col.is_total and not col.is_empty and col.prctr:
                    all_columns.append(col)
        
        rows_template = data.pages[0].rows
        
        cell_map: dict[tuple[int, str], Decimal] = {}
        for page in data.pages:
            for row in page.rows:
                for col_idx, cell in enumerate(row.cells):
                    col = page.columns[col_idx]
                    if col.is_total or col.is_empty or not col.prctr:
                        continue
                    if not cell.is_empty and cell.amount != 0:
                        cell_map[(row.d_seq, col.prctr)] = cell.amount
        
        # Row 1: 2 empty cells + Profit Center codes
        for c_idx, col in enumerate(all_columns, start=3):
            ws.cell(row=1, column=c_idx, value=col.prctr.strip())
        
        # Row 2: 2 empty cells + Profit Center names
        for c_idx, col in enumerate(all_columns, start=3):
            ws.cell(row=2, column=c_idx, value=col.ktext)
        
        # Data rows
        from openpyxl.styles import Alignment
        
        for r_offset, row in enumerate(rows_template):
            r_idx = 3 + r_offset
            
            ws.cell(row=r_idx, column=1, value=row.code)
            cell_text = ws.cell(row=r_idx, column=2, value=row.text)
            
            indent_level = max(0, row.tlevel - 3)
            if indent_level > 0:
                cell_text.alignment = Alignment(indent=indent_level)
            
            for c_idx, col in enumerate(all_columns, start=3):
                amount = cell_map.get((row.d_seq, col.prctr))
                if amount is None or amount == 0:
                    continue
                c = ws.cell(row=r_idx, column=c_idx, value=float(amount))
                c.number_format = '#,##0.00;-#,##0.00;'
        
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 50
        for c_idx in range(3, 3 + len(all_columns)):
            ws.column_dimensions[self._col_letter(c_idx)].width = 14
        
        ws.freeze_panes = ws.cell(row=3, column=3)
    
    @staticmethod
    def _col_letter(col_idx: int) -> str:
        letters = ''
        while col_idx > 0:
            col_idx, rem = divmod(col_idx - 1, 26)
            letters = chr(65 + rem) + letters
        return letters
