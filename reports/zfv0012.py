"""
=============================================================================
  ZFV0012 - Profit Center: Increase and Decrease list
  (Port tu ABAP ZRFV0012)
=============================================================================

Bao cao chi tiet tang/giam theo Profit Center Group hierarchy x Account Group.
Layout MA TRAN:
  - Cot: Profit Center Group hierarchy + Profit Centers (max 6/page)
  - Hang: Position rows tu FS Version (Account Groups, type='P')
  - Cell: amount + ratio (% Production hoac % Sales)

V010 convention: KOKRS = BUKRS = V010
=============================================================================
"""
from __future__ import annotations

import io
import logging
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from typing import Optional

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

COLUMNS_PER_PAGE = 6
DEFAULT_KTOPL = 'PCV'
DEFAULT_VERSN = 'WIN2'
DEFAULT_SETNM = 'PCV'
DEFAULT_STCLS = '0106'
DEFAULT_STAGR = 'A000'
DEFAULT_P_GRP = 'A000'
DEFAULT_S_GRP = 'E99Z-00'
PL_CONTAINER_NAME_PREFIX = '4XXX-9XXX'

DEFAULT_GLPCT_RLDNR = '8A'
DEFAULT_GLPCT_RRCTY = '0'
DEFAULT_GLPCT_RVERS = '000'

DISPLAY_MODE_ALL = 'all'
DISPLAY_MODE_GROUPS_ONLY = 'groups'
DISPLAY_MODE_LEVEL1 = 'level1'

NODE_TYPE_POSITION = 'P'
NODE_TYPE_ACCOUNT = 'A'
NODE_TYPE_GL = 'G'

MONTH_NAMES_EN = {
    1: 'January',  2: 'February', 3: 'March',     4: 'April',
    5: 'May',      6: 'June',     7: 'July',      8: 'August',
    9: 'September', 10: 'October', 11: 'November', 12: 'December',
}


# =============================================================================
# PARAMETERS DATACLASS + FORM
# =============================================================================

@dataclass
class IncreaseDecreaseParams:
    bukrs: str
    gjahr: int
    monat_from: int
    monat_to: int
    versn: str = DEFAULT_VERSN
    bukrs_group: str = ''
    setnm: str = DEFAULT_SETNM
    display_mode: str = DISPLAY_MODE_ALL
    hide_zero_pc: bool = False
    print_date_stamp: bool = False
    stcls: str = DEFAULT_STCLS
    rldnr: str = DEFAULT_GLPCT_RLDNR
    rrcty: str = DEFAULT_GLPCT_RRCTY
    rvers: str = DEFAULT_GLPCT_RVERS
    stagr: str = DEFAULT_STAGR
    ktopl: str = DEFAULT_KTOPL
    p_grp: str = DEFAULT_P_GRP
    s_grp: str = DEFAULT_S_GRP


class IncreaseDecreaseParamsForm(forms.Form):
    bukrs = forms.CharField(label='Company Code', max_length=4,
        initial='V010', required=True, help_text='PA-BUKR1')
    gjahr = forms.IntegerField(label='Fiscal Year', min_value=2000, max_value=2099,
        required=True)
    monat_from = forms.IntegerField(label='Period From', min_value=1, max_value=12,
        required=True)
    monat_to = forms.IntegerField(label='Period To', min_value=1, max_value=12,
        required=False, help_text='Empty if single period')
    versn = forms.CharField(label='FS Version', max_length=4,
        initial=DEFAULT_VERSN, required=True, help_text=f'Default: {DEFAULT_VERSN}')
    bukrs_group = forms.CharField(label='Company Code (Prof Ctr Group)', max_length=4,
        initial='V010', required=True, help_text='PA-BUKR2 - thuong giong Company Code')
    setnm = forms.CharField(label='Profit Center Group', max_length=24,
        initial=DEFAULT_SETNM, required=True, help_text='PA-SETNM')
    display_mode = forms.ChoiceField(label='Display mode',
        choices=[
            (DISPLAY_MODE_ALL, 'All (Prof Ctr Group and Profit Center)'),
            (DISPLAY_MODE_GROUPS_ONLY, 'Only Prof Ctr Group'),
            (DISPLAY_MODE_LEVEL1, '1st level Prof Ctr Group'),
        ],
        initial=DISPLAY_MODE_ALL, required=True)
    hide_zero_pc = forms.BooleanField(label='Hide Prof Ctr with 0 amount',
        required=False, initial=False)
    print_date_stamp = forms.BooleanField(label='Print date stamp',
        required=False, initial=False)
    stcls = forms.CharField(label='Set Class', max_length=4,
        initial=DEFAULT_STCLS, required=True)
    rldnr = forms.CharField(label='Ledger', max_length=2,
        initial=DEFAULT_GLPCT_RLDNR, required=True)
    rrcty = forms.CharField(label='Record Type', max_length=1,
        initial=DEFAULT_GLPCT_RRCTY, required=True)
    rvers = forms.CharField(label='Version', max_length=3,
        initial=DEFAULT_GLPCT_RVERS, required=True)
    stagr = forms.CharField(label='Statistical key figure', max_length=4,
        initial=DEFAULT_STAGR, required=True,
        help_text='Default A000 - production volume figure')
    ktopl = forms.CharField(label='Chart of Accounts', max_length=4,
        initial=DEFAULT_KTOPL, required=True)
    p_grp = forms.CharField(label='Production Amount Group', max_length=7,
        initial=DEFAULT_P_GRP, required=True, help_text='Default A000')
    s_grp = forms.CharField(label='Sales Amount Group', max_length=7,
        initial=DEFAULT_S_GRP, required=True, help_text='Default E99Z-00')
    
    def clean(self):
        cleaned = super().clean()
        monat_from = cleaned.get('monat_from')
        monat_to = cleaned.get('monat_to')
        if monat_to is None or monat_to == '':
            cleaned['monat_to'] = monat_from
        elif monat_from and monat_to and monat_from > monat_to:
            raise forms.ValidationError('Period From phai <= Period To')
        
        text_fields = [
            'bukrs', 'versn', 'bukrs_group', 'setnm',
            'stcls', 'rldnr', 'rrcty', 'rvers', 'stagr',
            'ktopl', 'p_grp', 's_grp',
        ]
        for f in text_fields:
            v = cleaned.get(f)
            if v and isinstance(v, str):
                cleaned[f] = v.upper().strip()
        
        return cleaned


# =============================================================================
# COLUMN/ROW MODELS
# =============================================================================

@dataclass
class ColumnInfo:
    col_code: str
    col_text: str
    level: int
    parent_code: str = ''
    is_group: bool = True
    member_prctrs: list[str] = field(default_factory=list)


@dataclass
class PositionRow:
    versvalue: str
    keytxt: str
    index: int
    tlevel: int
    
    @property
    def is_subtotal(self) -> bool:
        return len(self.versvalue) >= 4 and self.versvalue[3] == 'Z'
    
    @property
    def is_section_start(self) -> bool:
        v = self.versvalue
        if len(v) == 4:
            return v[1:4] == '000'
        if len(v) >= 7:
            return v[1:4] == '000' and v[4] == '-' and v[5:7] == '00'
        return False


@dataclass
class CellData:
    amount: Decimal = Decimal('0')
    ratio: Decimal = Decimal('0')
    
    @property
    def is_zero(self) -> bool:
        return self.amount == 0
    
    @property
    def amount_formatted(self) -> str:
        if self.amount == 0:
            return ''
        return f'{float(self.amount):,.2f}'
    
    @property
    def ratio_formatted(self) -> str:
        if self.amount == 0 or self.ratio == 0:
            return ''
        return f'{float(self.ratio):,.1f}'


@dataclass
class ReportRow:
    position: PositionRow
    cells: list[CellData]


@dataclass
class ReportPage:
    page_no: int
    columns: list[ColumnInfo]
    rows: list[ReportRow]


@dataclass
class IncreaseDecreaseData:
    pages: list[ReportPage]
    period_label: str
    fiscal_year: int
    company_code: str
    company_name: str
    currency: str
    setnm: str
    setnm_description: str
    display_mode: str
    print_date: Optional[str] = None


# =============================================================================
# AGGREGATOR (unchanged - no SAP calls)
# =============================================================================

class IncreaseDecreaseAggregator:
    
    def __init__(
        self,
        hierarchy: dict,
        finsver_tree: FSVersionTree,
        glpct_rows: list[dict],
        kstar_to_bilkt: dict[str, str],
        cepct_texts: dict[str, str],
        params: IncreaseDecreaseParams,
        all_pcs_in_kokrs: list[str] = None,
    ):
        self.hierarchy = hierarchy
        self.tree = finsver_tree
        self.glpct_rows = glpct_rows
        self.kstar_to_bilkt = kstar_to_bilkt
        self.cepct_texts = cepct_texts
        self.params = params
        if all_pcs_in_kokrs:
            self.all_pcs_in_kokrs = set(all_pcs_in_kokrs)
        else:
            self.all_pcs_in_kokrs = {
                r['RPRCTR'] for r in glpct_rows if r.get('RPRCTR')
            }
        
        self.all_columns: list[ColumnInfo] = []
        self.position_rows: list[PositionRow] = []
        self.cell_data: dict[tuple[str, int], CellData] = {}
        self.production_per_col: dict[str, Decimal] = {}
        self.sales_per_col: dict[str, Decimal] = {}
    
    def run(self) -> list[ReportPage]:
        self._build_column_tree()
        self._build_position_rows()
        self._collect_amounts()
        self._compute_ratios()
        self._filter_columns()
        return self._paginate()
    
    def _build_column_tree(self) -> None:
        root = self.hierarchy['root']
        self.all_columns = []
        self._abap_treesub(root, level=0, parent_code='')
    
    def _abap_treesub(self, group_name: str, level: int, parent_code: str) -> None:
        descriptions = self.hierarchy.get('descriptions', {})
        leaves = self.hierarchy.get('leaves', {}).get(group_name, [])
        children = self.hierarchy.get('children', {}).get(group_name, [])
        
        log.info(
            f"ABAP_TREESUB group='{group_name}' level={level} "
            f"intervals={len(leaves)} children={len(children)}"
        )
        if leaves and len(leaves) <= 20:
            log.info(f"  intervals: {leaves}")
        if children and len(children) <= 20:
            log.info(f"  children: {children}")
        
        has_children = len(children) > 0
        direct_pcs = self._expand_leaves(leaves, sort_alphabetical=not has_children)
        if direct_pcs and len(direct_pcs) <= 20:
            log.info(f"  -> expanded PCs (sort={'A-Z' if not has_children else 'LINEID'}): {direct_pcs}")
        for prctr in direct_pcs:
            self.all_columns.append(ColumnInfo(
                col_code=prctr,
                col_text=self.cepct_texts.get(prctr, ''),
                level=level + 1,
                parent_code=group_name,
                is_group=False,
                member_prctrs=[prctr],
            ))
        
        for child_group in children:
            self._abap_treesub(
                child_group,
                level=level + 1,
                parent_code=group_name,
            )
        
        group_members = self._collect_all_pcs_under(group_name)
        group_desc = descriptions.get(group_name, group_name)
        self.all_columns.append(ColumnInfo(
            col_code=group_name,
            col_text=group_desc,
            level=level,
            parent_code=parent_code,
            is_group=True,
            member_prctrs=group_members,
        ))
    
    def _expand_leaves(self, leaves: list[tuple[str, str]],
                       sort_alphabetical: bool = False) -> list[str]:
        result: list[str] = []
        seen: set[str] = set()
        
        for valfrom, valto in leaves:
            vf = valfrom.strip()
            vt = (valto or vf).strip()
            
            if vf == vt:
                if vf in self.all_pcs_in_kokrs and vf not in seen:
                    result.append(vf)
                    seen.add(vf)
            else:
                pcs_in_range = sorted(
                    pc for pc in self.all_pcs_in_kokrs if vf <= pc <= vt
                )
                for pc in pcs_in_range:
                    if pc not in seen:
                        result.append(pc)
                        seen.add(pc)
        
        if sort_alphabetical:
            result = sorted(result)
        
        return result
    
    def _collect_all_pcs_under(self, group_name: str) -> list[str]:
        result: list[str] = []
        seen: set[str] = set()
        
        for pc in self._expand_leaves(self.hierarchy.get('leaves', {}).get(group_name, [])):
            if pc not in seen:
                result.append(pc)
                seen.add(pc)
        
        for child in self.hierarchy.get('children', {}).get(group_name, []):
            for pc in self._collect_all_pcs_under(child):
                if pc not in seen:
                    result.append(pc)
                    seen.add(pc)
        
        return result
    
    def _build_position_rows(self) -> None:
        nodes = self.tree.nodes
        
        in_target_subtree = False
        positions_raw: list[tuple[int, FSNodeInfo]] = []
        
        for i, node in enumerate(nodes):
            if node.tlevel == 1 and node.node_type == 'R':
                continue
            
            group_str = (node.group or '').strip()
            
            if node.tlevel == 2 and node.node_type == 'P':
                if group_str.startswith(PL_CONTAINER_NAME_PREFIX):
                    in_target_subtree = True
                    continue
                else:
                    in_target_subtree = False
            
            if not in_target_subtree:
                continue
            
            if node.node_type == 'P':
                text_upper = (node.text or '').strip().upper()
                if group_str.endswith('-ZZ') or group_str.endswith('-ZZZ'):
                    continue
                if text_upper == 'LINE':
                    continue
                positions_raw.append((i, node))
        
        positions_raw.sort(key=lambda x: (x[1].group or '').strip())
        
        self.position_rows = []
        for new_idx, (_, node) in enumerate(positions_raw):
            self.position_rows.append(PositionRow(
                versvalue=(node.group or '').strip(),
                keytxt=node.text or '',
                index=new_idx,
                tlevel=node.tlevel,
            ))
        
        log.info(
            f"ZFV0012 position rows: {len(self.position_rows)} Position nodes "
            f"(subtree {PL_CONTAINER_NAME_PREFIX})"
        )
    
    def _collect_amounts(self) -> None:
        p = self.params
        
        bilkt_to_positions = self._build_bilkt_to_position_map()
        pc_to_columns = self._build_pc_to_column_map()
        
        production_pos = None
        for pos in self.position_rows:
            if pos.versvalue == p.p_grp:
                production_pos = pos
                break
        if production_pos is None:
            log.warning(f"ZFV0012: Production group {p.p_grp} not found in FS Version")
        
        sales_pos = None
        for pos in self.position_rows:
            if pos.versvalue == p.s_grp:
                sales_pos = pos
                break
        if sales_pos is None:
            log.warning(f"ZFV0012: Sales group {p.s_grp} not found in FS Version")
        
        for row in self.glpct_rows:
            prctr = row['RPRCTR']
            racct = row['RACCT']
            stagr = row['STAGR']
            amount_hsl = row['AMOUNT_HSL']
            amount_msl = row['AMOUNT_MSL']
            
            cols_containing_pc = pc_to_columns.get(prctr, [])
            if not cols_containing_pc:
                continue
            
            if stagr == p.stagr:
                if production_pos is not None and amount_msl != 0:
                    for col_code in cols_containing_pc:
                        key = (col_code, production_pos.index)
                        cell = self.cell_data.setdefault(key, CellData())
                        cell.amount += amount_msl
                continue
            
            if amount_hsl == 0:
                continue
            
            bilkt = self.kstar_to_bilkt.get(racct, '')
            if not bilkt:
                continue
            
            positions = bilkt_to_positions.get(bilkt, [])
            if not positions:
                continue
            
            for col_code in cols_containing_pc:
                for pos in positions:
                    key = (col_code, pos.index)
                    cell = self.cell_data.setdefault(key, CellData())
                    cell.amount += amount_hsl
        
        if production_pos is not None:
            for col in self.all_columns:
                key = (col.col_code, production_pos.index)
                cell = self.cell_data.get(key)
                if cell:
                    self.production_per_col[col.col_code] = cell.amount
        
        if sales_pos is not None:
            for col in self.all_columns:
                key = (col.col_code, sales_pos.index)
                cell = self.cell_data.get(key)
                if cell:
                    self.sales_per_col[col.col_code] = cell.amount
        
        log.info(
            f"ZFV0012 collected: {len(self.cell_data)} cells, "
            f"production cols: {len(self.production_per_col)}, "
            f"sales cols: {len(self.sales_per_col)}"
        )
    
    def _build_bilkt_to_position_map(self) -> dict[str, list[PositionRow]]:
        nodes = self.tree.nodes
        
        bilkts_with_data: set[str] = set()
        for row in self.glpct_rows:
            racct = row['RACCT']
            bilkt = self.kstar_to_bilkt.get(racct, '')
            if bilkt:
                bilkts_with_data.add(bilkt)
        
        versvalue_to_pos: dict[str, PositionRow] = {}
        for pos in self.position_rows:
            versvalue_to_pos[pos.versvalue] = pos
        
        result: dict[str, list[PositionRow]] = {}
        in_target_subtree = False
        position_stack: list[PositionRow] = []
        
        for node in nodes:
            if node.tlevel == 1 and node.node_type == 'R':
                continue
            
            group_str = (node.group or '').strip()
            
            if node.tlevel == 2 and node.node_type == 'P':
                if group_str.startswith(PL_CONTAINER_NAME_PREFIX):
                    in_target_subtree = True
                    position_stack = []
                    continue
                else:
                    in_target_subtree = False
                    position_stack = []
            
            if not in_target_subtree:
                continue
            
            if node.node_type == 'P':
                while position_stack and position_stack[-1].tlevel >= node.tlevel:
                    position_stack.pop()
                pos = versvalue_to_pos.get(group_str)
                if pos:
                    position_stack.append(pos)
            
            elif node.node_type == 'A':
                rfrom = node.racct or ''
                rto = node.racct_to or rfrom
                if not rfrom:
                    continue
                for bilkt in bilkts_with_data:
                    if rfrom <= bilkt <= rto:
                        result.setdefault(bilkt, []).extend(position_stack)
            
            elif node.node_type == 'G':
                racct = node.racct or ''
                if racct in bilkts_with_data:
                    result.setdefault(racct, []).extend(position_stack)
        
        for bilkt in result:
            seen_idx = set()
            unique = []
            for pos in result[bilkt]:
                if pos.index not in seen_idx:
                    seen_idx.add(pos.index)
                    unique.append(pos)
            result[bilkt] = unique
        
        return result
    
    def _build_pc_to_column_map(self) -> dict[str, list[str]]:
        result: dict[str, list[str]] = {}
        for col in self.all_columns:
            for pc in col.member_prctrs:
                result.setdefault(pc, []).append(col.col_code)
        return result
    
    def _compute_ratios(self) -> None:
        for (col_code, pos_idx), cell in self.cell_data.items():
            if cell.amount == 0:
                continue
            
            if pos_idx >= len(self.position_rows):
                continue
            pos = self.position_rows[pos_idx]
            
            first_char = pos.versvalue[:1].upper() if pos.versvalue else ''
            
            if first_char in ('A', 'B', 'C', 'D'):
                production = self.production_per_col.get(col_code, Decimal('0'))
                if production != 0:
                    cell.ratio = cell.amount / production * Decimal('100')
            else:
                sales = self.sales_per_col.get(col_code, Decimal('0'))
                if sales != 0:
                    cell.ratio = cell.amount / sales * Decimal('100') * Decimal('-1')
    
    def _filter_columns(self) -> None:
        p = self.params
        filtered = []
        
        for col in self.all_columns:
            if p.display_mode == DISPLAY_MODE_GROUPS_ONLY:
                if not col.is_group:
                    continue
            elif p.display_mode == DISPLAY_MODE_LEVEL1:
                if not col.is_group:
                    continue
                if col.level > 1:
                    continue
            
            if p.hide_zero_pc and not col.is_group:
                has_nonzero = False
                for pos in self.position_rows:
                    cell = self.cell_data.get((col.col_code, pos.index))
                    if cell and cell.amount != 0:
                        has_nonzero = True
                        break
                if not has_nonzero:
                    continue
            
            filtered.append(col)
        
        log.info(
            f"ZFV0012 columns after filter: {len(filtered)}/{len(self.all_columns)} "
            f"(mode={p.display_mode}, hide_zero={p.hide_zero_pc})"
        )
        self.all_columns = filtered
    
    def _paginate(self) -> list[ReportPage]:
        pages: list[ReportPage] = []
        
        if not self.all_columns:
            return pages
        
        n = len(self.all_columns)
        for page_start in range(0, n, COLUMNS_PER_PAGE):
            page_cols = self.all_columns[page_start:page_start + COLUMNS_PER_PAGE]
            
            rows = []
            for pos in self.position_rows:
                cells = []
                for col in page_cols:
                    cell = self.cell_data.get((col.col_code, pos.index), CellData())
                    cells.append(cell)
                rows.append(ReportRow(position=pos, cells=cells))
            
            pages.append(ReportPage(
                page_no=len(pages) + 1,
                columns=page_cols,
                rows=rows,
            ))
        
        log.info(f"ZFV0012 paginated: {len(pages)} pages, {n} columns total")
        return pages


# =============================================================================
# BASE REPORT
# =============================================================================

class IncreaseDecreaseReport(BaseReport):
    name = 'Profit Center Increase/Decrease List'
    program_id = 'ZRFV0012'
    
    def __init__(
        self,
        params: IncreaseDecreaseParams,
        renderer: Renderer,
        user_context: dict = None,
        fiscal_calendar_cls=JapaneseFiscalCalendar,
    ):
        super().__init__(params=params, renderer=renderer)
        self.user_context = user_context
        self.fiscal_calendar_cls = fiscal_calendar_cls
        self._company_info: Optional[CompanyInfo] = None
    
    def validate(self) -> None:
        p = self.params
        if not p.bukrs:
            raise ValidationError('bukrs', 'Company Code la bat buoc')
        if not (1 <= p.monat_from <= 12):
            raise ValidationError('monat_from', 'Period from phai 1-12')
        if not (1 <= p.monat_to <= 12):
            raise ValidationError('monat_to', 'Period to phai 1-12')
        if p.monat_from > p.monat_to:
            raise ValidationError('monat_to', 'Period from phai <= Period to')
        if not p.setnm:
            raise ValidationError('setnm', 'Profit Center Group la bat buoc')
        
        if p.monat_from == p.monat_to:
            period_label = f'Fiscal Year {p.gjahr}  Period {p.monat_from:02d}'
        else:
            period_label = (
                f'Fiscal Year {p.gjahr}  Period '
                f'{p.monat_from:02d}-{p.monat_to:02d}'
            )
        self.context.metadata['period_label'] = period_label
        
        self._fiscal_period_to = self.fiscal_calendar_cls.to_fiscal_period(
            year=self._calendar_year(p),
            month=self._calendar_month(p),
        )
        self._fiscal_period_from = self.fiscal_calendar_cls.to_fiscal_period(
            year=self._calendar_year_from(p),
            month=self._calendar_month_from(p),
        )
        
        self.context.metadata['first_day'] = self._fiscal_period_from.first_day
        self.context.metadata['last_day'] = self._fiscal_period_to.last_day
        
        if p.print_date_stamp:
            self.context.metadata['print_date'] = date.today().strftime('%d/%m/%Y')
    
    def _calendar_month(self, p: IncreaseDecreaseParams) -> int:
        m = ((self.fiscal_calendar_cls.fiscal_start_month - 1 + p.monat_to)
             % 12) + 1
        return m
    
    def _calendar_month_from(self, p: IncreaseDecreaseParams) -> int:
        m = ((self.fiscal_calendar_cls.fiscal_start_month - 1 + p.monat_from)
             % 12) + 1
        return m
    
    def _calendar_year(self, p: IncreaseDecreaseParams) -> int:
        m = self._calendar_month(p)
        if m >= self.fiscal_calendar_cls.fiscal_start_month:
            return p.gjahr
        else:
            return p.gjahr + 1
    
    def _calendar_year_from(self, p: IncreaseDecreaseParams) -> int:
        m = self._calendar_month_from(p)
        if m >= self.fiscal_calendar_cls.fiscal_start_month:
            return p.gjahr
        else:
            return p.gjahr + 1
    
    def fetch_data(self):
        p = self.params
        bukrs_group = p.bukrs_group or p.bukrs
        
        with SAPClient() as sap:
            # 1. Company info
            self._company_info = CompanyInfoService.get(sap, p.bukrs)
            self.context.metadata['company'] = self._company_info
            
            # 2. Get KOKRS for BUKRS (for amount queries)
            kokrs_amount = ProfitCenterService.get_kokrs_for_bukrs(sap, p.bukrs)
            
            # 3. Get KOKRS for BUKRS_GROUP (for Profit Center Group hierarchy)
            if bukrs_group == p.bukrs:
                kokrs_group = kokrs_amount
            else:
                kokrs_group = ProfitCenterService.get_kokrs_for_bukrs(sap, bukrs_group)
            
            # 4. Load Profit Center Group hierarchy
            hierarchy = ProfitCenterService.get_hierarchy(
                sap_client=sap,
                kokrs=kokrs_group,
                setname=p.setnm,
                setclass=p.stcls,
                spras='E',
            )
            if not hierarchy.get('descriptions'):
                log.warning(f"ZFV0012: No descriptions loaded for SETCLASS={p.stcls} KOKRS={kokrs_group}")
            if p.setnm not in hierarchy.get('descriptions', {}):
                log.warning(
                    f"ZFV0012: Profit Center Group '{p.setnm}' khong tim thay "
                    f"trong SETHEADERT (SETCLASS={p.stcls}, SUBCLASS={kokrs_group})"
                )
            
            # 5. Get GLPCT data (full: HSL + MSL)
            # Returns list[dict] with RBUKRS, RPRCTR, KOKRS, RACCT, STAGR,
            # AMOUNT_HSL (Decimal), AMOUNT_MSL (Decimal)
            glpct_rows = ProfitCenterService.get_full_summed(
                sap_client=sap,
                kokrs=kokrs_amount,
                bukrs=p.bukrs,
                gjahr=str(p.gjahr),
                monat_from=p.monat_from,
                monat_to=p.monat_to,
                rldnr=p.rldnr,
                rrcty=p.rrcty,
                rvers=p.rvers,
                stagr=p.stagr,
            )
            
            # 5b. Load CEPC master (tat ca PCs trong KOKRS, validity period)
            first_day_str = self.context.metadata['first_day'].strftime('%Y%m%d')
            last_day_str = self.context.metadata['last_day'].strftime('%Y%m%d')
            cepc_master = ProfitCenterService.get_centers_in_kokrs(
                sap_client=sap,
                kokrs=kokrs_group,
                valid_from=first_day_str,
                valid_to=last_day_str,
            )
            all_pcs_in_kokrs = sorted({r['PRCTR'] for r in cepc_master if r.get('PRCTR')})
            log.info(f"ZFV0012: CEPC master loaded {len(all_pcs_in_kokrs)} PCs in KOKRS={kokrs_group}")
            
            # 6. CEPCT - Profit Center names
            datbi_min = self.context.metadata['last_day'].strftime('%Y%m%d')
            cepct_rows = ProfitCenterService.get_texts(
                sap_client=sap,
                kokrs=kokrs_group,
                prctr_list=all_pcs_in_kokrs,
                datbi_min=datbi_min,
                spras='E',
            )
            cepct_rows.sort(
                key=lambda r: (r.get('PRCTR', ''), r.get('DATBI', '')),
                reverse=True,
            )
            cepct_texts: dict[str, str] = {}
            for r in cepct_rows:
                pc_raw = r.get('PRCTR', '').strip()
                if pc_raw and pc_raw not in cepct_texts:
                    cepct_texts[pc_raw] = r.get('KTEXT', '').strip()
            
            # 7. SKA1 BILKT mapping
            unique_kstars = sorted({r['RACCT'] for r in glpct_rows if r.get('RACCT')})
            kstar_to_bilkt = BilanzKontoService.get_bilkt_map(
                sap_client=sap, ktopl=p.ktopl, saknr_list=unique_kstars,
            )
            
            # 8. Load FS Version
            fs_service = FSVersionService(p.versn)
            tree = fs_service.load_tree(sap)
            
            return hierarchy, tree, glpct_rows, kstar_to_bilkt, cepct_texts, all_pcs_in_kokrs
    
    def process_data(self, raw_data):
        hierarchy, tree, glpct_rows, kstar_to_bilkt, cepct_texts, all_pcs_in_kokrs = raw_data
        
        p = self.params
        meta = self.context.metadata
        
        aggregator = IncreaseDecreaseAggregator(
            hierarchy=hierarchy,
            finsver_tree=tree,
            glpct_rows=glpct_rows,
            kstar_to_bilkt=kstar_to_bilkt,
            cepct_texts=cepct_texts,
            params=p,
            all_pcs_in_kokrs=all_pcs_in_kokrs,
        )
        pages = aggregator.run()
        
        company = self._company_info
        setnm_desc = hierarchy.get('descriptions', {}).get(p.setnm, p.setnm)
        
        return IncreaseDecreaseData(
            pages=pages,
            period_label=meta['period_label'],
            fiscal_year=p.gjahr,
            company_code=p.bukrs,
            company_name=company.name if company else '',
            currency=company.waers if company else '',
            setnm=p.setnm,
            setnm_description=setnm_desc,
            display_mode=p.display_mode,
            print_date=meta.get('print_date'),
        )


# =============================================================================
# EXCEL RENDERER (unchanged - no SAP calls)
# =============================================================================

class IncreaseDecreaseExcelRenderer(ExcelRendererBase):
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
        
        data: IncreaseDecreaseData = context.data
        
        if not data.pages:
            ws = workbook.create_sheet(title='No Data')
            ws['A1'] = 'No data found for the selected criteria.'
            return
        
        ws = workbook.create_sheet(title='Increase Decrease (PCA)')
        
        all_columns: list[ColumnInfo] = []
        for page in data.pages:
            for col in page.columns:
                all_columns.append(col)
        
        cell_map: dict[tuple[str, int], CellData] = {}
        for page in data.pages:
            for row in page.rows:
                for col_idx, cell in enumerate(row.cells):
                    col = page.columns[col_idx]
                    if not cell.is_zero:
                        cell_map[(col.col_code, row.position.index)] = cell
        
        header_font = Font(bold=True)
        header_fill = PatternFill('solid', start_color='DBE5F1')
        header_align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
        header_align_left = Alignment(horizontal='left', vertical='center')
        thin_border = Border(
            left=Side(style='thin', color='A0A0A0'),
            right=Side(style='thin', color='A0A0A0'),
            top=Side(style='thin', color='A0A0A0'),
            bottom=Side(style='thin', color='A0A0A0'),
        )
        
        # Row 1 & 2 & 3: HEADER
        c_a1 = ws.cell(row=1, column=1, value='Account Group')
        c_b1 = ws.cell(row=1, column=2, value='Profit Center / Group')
        c_a1.font = header_font; c_a1.fill = header_fill; c_a1.alignment = header_align_left; c_a1.border = thin_border
        c_b1.font = header_font; c_b1.fill = header_fill; c_b1.alignment = header_align_left; c_b1.border = thin_border
        
        ws.merge_cells(start_row=1, start_column=1, end_row=3, end_column=1)
        ws.merge_cells(start_row=1, start_column=2, end_row=3, end_column=2)
        
        for c_idx, col in enumerate(all_columns):
            base_col = 3 + c_idx * 2
            
            c_code = ws.cell(row=1, column=base_col, value=col.col_code.strip())
            c_code.font = header_font
            c_code.fill = header_fill
            c_code.alignment = header_align_center
            c_code.border = thin_border
            ws.cell(row=1, column=base_col + 1).border = thin_border
            ws.merge_cells(start_row=1, start_column=base_col,
                          end_row=1, end_column=base_col + 1)
            
            c_name = ws.cell(row=2, column=base_col, value=col.col_text)
            c_name.font = header_font
            c_name.fill = header_fill
            c_name.alignment = header_align_center
            c_name.border = thin_border
            ws.cell(row=2, column=base_col + 1).border = thin_border
            ws.merge_cells(start_row=2, start_column=base_col,
                          end_row=2, end_column=base_col + 1)
            
            c_amt_h = ws.cell(row=3, column=base_col, value='Amount')
            c_amt_h.font = header_font; c_amt_h.fill = header_fill
            c_amt_h.alignment = header_align_center; c_amt_h.border = thin_border
            c_rat_h = ws.cell(row=3, column=base_col + 1, value='Ratio (%)')
            c_rat_h.font = header_font; c_rat_h.fill = header_fill
            c_rat_h.alignment = header_align_center; c_rat_h.border = thin_border
        
        ws.row_dimensions[1].height = 18
        ws.row_dimensions[2].height = 28
        ws.row_dimensions[3].height = 16
        
        positions = [row.position for row in data.pages[0].rows]
        
        for r_offset, pos in enumerate(positions):
            r_idx = 4 + r_offset
            
            c_code = ws.cell(row=r_idx, column=1, value=pos.versvalue)
            c_code.alignment = Alignment(horizontal='left', vertical='top')
            
            c_text = ws.cell(row=r_idx, column=2, value=pos.keytxt)
            c_text.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            
            if pos.is_subtotal:
                subtotal_fill = PatternFill('solid', start_color='D9E7F5')
                c_code.font = Font(bold=True)
                c_text.font = Font(bold=True)
                c_code.fill = subtotal_fill
                c_text.fill = subtotal_fill
            
            for c_idx, col in enumerate(all_columns):
                base_col = 3 + c_idx * 2
                cell_obj = cell_map.get((col.col_code, pos.index))
                
                c_amt = ws.cell(row=r_idx, column=base_col)
                c_rat = ws.cell(row=r_idx, column=base_col + 1)
                c_amt.alignment = Alignment(horizontal='right', vertical='top')
                c_rat.alignment = Alignment(horizontal='right', vertical='top')
                
                if cell_obj and not cell_obj.is_zero:
                    c_amt.value = float(cell_obj.amount)
                    c_amt.number_format = '#,##0.00;-#,##0.00;'
                    if cell_obj.ratio != 0:
                        c_rat.value = float(cell_obj.ratio)
                        c_rat.number_format = '#,##0.0;-#,##0.0;'
                
                if pos.is_subtotal:
                    subtotal_fill = PatternFill('solid', start_color='D9E7F5')
                    c_amt.font = Font(bold=True)
                    c_rat.font = Font(bold=True)
                    c_amt.fill = subtotal_fill
                    c_rat.fill = subtotal_fill
        
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 38
        for c_idx in range(len(all_columns)):
            base_col = 3 + c_idx * 2
            ws.column_dimensions[get_column_letter(base_col)].width = 14
            ws.column_dimensions[get_column_letter(base_col + 1)].width = 9
        
        ws.freeze_panes = ws.cell(row=4, column=3)
    
    @staticmethod
    def _col_letter(col_idx: int) -> str:
        from openpyxl.utils import get_column_letter
        return get_column_letter(col_idx)
