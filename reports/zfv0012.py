"""
=============================================================================
  ZFV0012 - Profit Center: Increase and Decrease list
  (Port tu ABAP ZRFV0012)
=============================================================================

Bao cao chi tiet tang/giam theo Profit Center Group hierarchy x Account Group.

Layout MA TRAN:
  - Cot: Profit Center Group hierarchy + Profit Centers (max 6/page)
    Cay group co the multi-level. Vd:
        PCV (root)
          PCV-MFG       (level 1 - group)
            AAB00       (level 2 - prof ctr)
            ACB00
          PCV-SVC       (level 1 - group)
            GZB00
            GZB20
  - Hang: Position rows tu FS Version (Account Groups, type='P')
    KHONG show Account/G-L rows (chi tonsg theo Account Group).
  - Cell: amount + ratio (% Production hoac % Sales)
    - Account Group code bat dau A-D: ratio = amount / Production * 100
    - Account Group code khac:        ratio = amount / Sales * -100

Display modes (3 radio buttons):
  - RDA1: All (groups + individual profit centers) - DEFAULT
  - RDA2: Only Profit Center Groups
  - RDA3: 1st level Profit Center Groups only

Khac biet voi ZFV0011 (Expense Detail PCA):
  - Cot: hierarchy thay vi PC phang
  - Hang: chi Position (subtotal), khong show Account chi tiet
  - Co Production amount (STAGR='A000', dung MSL fields) va Sales amount
  - Co Ratio column ben canh moi amount
  - LMAX=6 thay vi 8
  - FS Version default WIN2 thay vi WIN1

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
)


log = logging.getLogger(__name__)


# =============================================================================
# CONSTANTS
# =============================================================================

# Max 6 columns per page (theo ABAP CON-LMAX = 6)
COLUMNS_PER_PAGE = 6

# Default Chart of Accounts (PA-KTOPL)
DEFAULT_KTOPL = 'PCV'

# Default Financial Statement Version (PA-VERSN)
DEFAULT_VERSN = 'WIN2'

# Default Profit Center Group (PA-SETNM)
DEFAULT_SETNM = 'PCV'

# Default Set Class (PA-STCLS) = 0106 = Profit Center Group
DEFAULT_STCLS = '0106'

# Default Statistical Key Figure (PA-STAGR)
DEFAULT_STAGR = 'A000'

# Default Production Group code (PA-P_GRP) - dung de tinh ratio
DEFAULT_P_GRP = 'A000'

# Default Sales Group code (PA-S_GRP) - dung de tinh ratio
DEFAULT_S_GRP = 'E99Z-00'

# Container name de filter subtree FS Version (chi giu P&L)
PL_CONTAINER_NAME_PREFIX = '4XXX-9XXX'

# Default GLPCT filter
DEFAULT_GLPCT_RLDNR = '8A'
DEFAULT_GLPCT_RRCTY = '0'
DEFAULT_GLPCT_RVERS = '000'

# Display modes (PA-RDA1/2/3)
DISPLAY_MODE_ALL = 'all'                # PA-RDA1 - all groups + PCs
DISPLAY_MODE_GROUPS_ONLY = 'groups'     # PA-RDA2 - only groups
DISPLAY_MODE_LEVEL1 = 'level1'          # PA-RDA3 - 1st level groups only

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
# PARAMETERS DATACLASS + FORM
# =============================================================================

@dataclass
class IncreaseDecreaseParams:
    bukrs: str                          # PA-BUKR1 (Company Code)
    gjahr: int                          # PA-RYEAR (Fiscal Year)
    monat_from: int                     # PA-MONAT-LOW
    monat_to: int                       # PA-MONAT-HIGH (= monat_from if single)
    versn: str = DEFAULT_VERSN          # PA-VERSN (FS Version)
    bukrs_group: str = ''               # PA-BUKR2 (Company Code for PC Group)
    setnm: str = DEFAULT_SETNM          # PA-SETNM (Profit Center Group)
    display_mode: str = DISPLAY_MODE_ALL  # PA-RDA1/RDA2/RDA3
    hide_zero_pc: bool = False          # PA-ZEROX
    print_date_stamp: bool = False      # PA-DSTMP
    stcls: str = DEFAULT_STCLS          # PA-STCLS
    rldnr: str = DEFAULT_GLPCT_RLDNR    # PA-RLDNR
    rrcty: str = DEFAULT_GLPCT_RRCTY    # PA-RRCTY
    rvers: str = DEFAULT_GLPCT_RVERS    # PA-RVERS
    stagr: str = DEFAULT_STAGR          # PA-STAGR
    ktopl: str = DEFAULT_KTOPL          # PA-KTOPL
    p_grp: str = DEFAULT_P_GRP          # PA-P_GRP
    s_grp: str = DEFAULT_S_GRP          # PA-S_GRP


class IncreaseDecreaseParamsForm(forms.Form):
    """
    Selection Screen form cho ZFV0012.
    Tuong duong ABAP selection screen SELECT01..SELECT08.
    """
    bukrs = forms.CharField(
        label='Company Code', max_length=4,
        initial='V010', required=True,
        help_text='PA-BUKR1',
    )
    gjahr = forms.IntegerField(
        label='Fiscal Year', min_value=2000, max_value=2099,
        required=True,
    )
    monat_from = forms.IntegerField(
        label='Period From', min_value=1, max_value=12, required=True,
    )
    monat_to = forms.IntegerField(
        label='Period To', min_value=1, max_value=12, required=False,
        help_text='Empty if single period',
    )
    versn = forms.CharField(
        label='FS Version', max_length=4,
        initial=DEFAULT_VERSN, required=True,
        help_text=f'Default: {DEFAULT_VERSN}',
    )
    bukrs_group = forms.CharField(
        label='Company Code (Prof Ctr Group)', max_length=4,
        initial='V010', required=True,
        help_text='PA-BUKR2 - thuong giong Company Code',
    )
    setnm = forms.CharField(
        label='Profit Center Group', max_length=24,
        initial=DEFAULT_SETNM, required=True,
        help_text='PA-SETNM',
    )
    display_mode = forms.ChoiceField(
        label='Display mode',
        choices=[
            (DISPLAY_MODE_ALL, 'All (Prof Ctr Group and Profit Center)'),
            (DISPLAY_MODE_GROUPS_ONLY, 'Only Prof Ctr Group'),
            (DISPLAY_MODE_LEVEL1, '1st level Prof Ctr Group'),
        ],
        initial=DISPLAY_MODE_ALL, required=True,
    )
    hide_zero_pc = forms.BooleanField(
        label='Hide Prof Ctr with 0 amount', required=False, initial=False,
    )
    print_date_stamp = forms.BooleanField(
        label='Print date stamp', required=False, initial=False,
    )
    # Advanced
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
        initial=DEFAULT_P_GRP, required=True,
        help_text='Default A000')
    s_grp = forms.CharField(label='Sales Amount Group', max_length=7,
        initial=DEFAULT_S_GRP, required=True,
        help_text='Default E99Z-00')
    
    def clean(self):
        cleaned = super().clean()
        monat_from = cleaned.get('monat_from')
        monat_to = cleaned.get('monat_to')
        if monat_to is None or monat_to == '':
            cleaned['monat_to'] = monat_from
        elif monat_from and monat_to and monat_from > monat_to:
            raise forms.ValidationError('Period From phai <= Period To')
        
        # Uppercase normalization cho tat ca text fields (SAP codes)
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
# COLUMN MODEL (Profit Center Group hierarchy + individual PC)
# =============================================================================

@dataclass
class ColumnInfo:
    """
    1 cot trong report. Co the la Profit Center Group hoac Profit Center rieng.
    
    Tuong duong ABAP PRCGTREE_REC + COLUMN_REC:
        - col_code: SETNAME (if group) hoac PRCTR (if individual)
        - col_text: Group description hoac PC name (KTEXT)
        - level: hierarchy level (0=root, 1=child group, 2=leaf PC, ...)
        - parent_code: code cua group cha (rong neu la root)
        - is_group: True if Group, False if individual PC
    """
    col_code: str           # SETNAME hoac PRCTR
    col_text: str           # description hoac KTEXT
    level: int              # hierarchy level
    parent_code: str = ''   # code cua group cha
    is_group: bool = True
    # member_prctrs: list cac PRCTR (10-char raw) thuoc cot nay
    # - Neu is_group: tat ca PRCTR cua descendants
    # - Neu not is_group: chi PRCTR cua chinh no
    member_prctrs: list[str] = field(default_factory=list)


# =============================================================================
# ROW MODEL (Position nodes tu FS Version)
# =============================================================================

@dataclass
class PositionRow:
    """1 hang trong report - tuong duong 1 Position node trong FS Version."""
    versvalue: str          # Code (Account Group, vd 'A000', 'B001-00')
    keytxt: str             # Group name (vd 'Production Amount')
    index: int              # Original FINSVER index (after sort DESC)
    tlevel: int             # Node level trong FS Version
    
    @property
    def is_subtotal(self) -> bool:
        """
        Subtotal detection theo SAP convention:
          - 'B99Z-00', 'C99Z-00', 'D99Z-00', 'E99Z-00', ..., 'K99Z-00', 'S99Z-00',
            'P99Z-00', 'L99Z-00', 'F99Z-00', 'G99Z-00', 'H99Z-00', 'J99Z-00',
            'X99Z-00', 'M99Z-00' (chua su dung)... 
          - Pattern: ky tu thu 4 (index 3) = 'Z'
            Vi du: 'B99Z-00' [B 9 9 Z - 0 0] -> index 3 la 'Z'
        Returns True neu day la subtotal row (cần in dam + underline trong SAP).
        """
        return len(self.versvalue) >= 4 and self.versvalue[3] == 'Z'
    
    @property
    def is_section_start(self) -> bool:
        """
        Section start: dong dau cua moi section (vd 'A000', 'B000-00', 'E000-00',
        'F000-00', ...). Tuc la code ket thuc '000' hoac '000-00'.
        Pattern: ky tu thu 2,3 deu la '0' va sau do la '0' hoac '0-00'.
        Vi du: 'A000', 'B000-00', 'E000-00', 'F000-00'
        Returns True neu day la section start (de tao margin tren trong UI).
        """
        v = self.versvalue
        # 'A000' (4 chars: chu cai + '000') hoac
        # 'B000-00' (7 chars: chu cai + '000-00')
        if len(v) == 4:
            return v[1:4] == '000'
        if len(v) >= 7:
            return v[1:4] == '000' and v[4] == '-' and v[5:7] == '00'
        return False


@dataclass
class CellData:
    """1 cell trong report - amount + ratio."""
    amount: Decimal = Decimal('0')
    ratio: Decimal = Decimal('0')      # %, with sign
    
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
    """1 hang du lieu trong report - PositionRow + cells across columns."""
    position: PositionRow
    cells: list[CellData]   # length = len(columns) of this page


@dataclass
class ReportPage:
    """1 trang report - subset of columns (max LMAX) + rows."""
    page_no: int
    columns: list[ColumnInfo]
    rows: list[ReportRow]


@dataclass
class IncreaseDecreaseData:
    """Toan bo du lieu cua report - pass tu process_data sang renderer."""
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
# AGGREGATOR
# =============================================================================

class IncreaseDecreaseAggregator:
    """
    Aggregate du lieu GLPCT theo cay Profit Center Group + Account Group.
    
    Pipeline (tuong duong ABAP):
      1. Build column tree (DFS from root group, expand Profit Centers)
      2. Build row list (Position nodes tu FS Version subtree '4XXX-9XXX')
      3. Collect amounts: GLPCT rows -> map (PRCTR, RACCT) -> amount
         + Map RACCT (G/L) -> BILKT (Group Account) via SKA1
      4. Roll-up vao Account Groups: REC2_TAB (RACCT) -> REC3_TAB (POS_INDEX)
      5. Roll-up vao Group hierarchy: cot child -> cot parent
      6. Compute ratio per cell:
         - VERSVALUE starts A-D: ratio = amount / Production * 100
         - VERSVALUE other:     ratio = amount / Sales * -100
      7. Filter columns theo display_mode (RDA1/2/3) va hide_zero_pc
      8. Paginate: split columns into pages of LMAX columns
    """
    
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
        """
        Args:
            hierarchy: tu load_profit_center_hierarchy(), keys:
                'root', 'descriptions', 'children', 'leaves'
            finsver_tree: cay FS Version
            glpct_rows: tu get_glpct_full_data() - co AMOUNT_HSL, AMOUNT_MSL
            kstar_to_bilkt: SKA1 mapping G/L Account -> Group Account
            cepct_texts: PRCTR -> KTEXT (Profit Center name)
            params: ExpenseDetailParams
            all_pcs_in_kokrs: tu CEPC master - list TAT CA PCs trong KOKRS
                (SAP hien thi het, khong chi PCs co data)
        """
        self.hierarchy = hierarchy
        self.tree = finsver_tree
        self.glpct_rows = glpct_rows
        self.kstar_to_bilkt = kstar_to_bilkt
        self.cepct_texts = cepct_texts
        self.params = params
        # CEPC master - tat ca PCs trong KOKRS. Neu khong co (fallback),
        # dung PCs co data trong GLPCT.
        if all_pcs_in_kokrs:
            self.all_pcs_in_kokrs = set(all_pcs_in_kokrs)
        else:
            self.all_pcs_in_kokrs = {
                r['RPRCTR'] for r in glpct_rows if r.get('RPRCTR')
            }
        
        # Output structures
        self.all_columns: list[ColumnInfo] = []
        self.position_rows: list[PositionRow] = []
        # data[(col_code, position_index)] = CellData
        self.cell_data: dict[tuple[str, int], CellData] = {}
        # Production amount per column (de tinh ratio)
        self.production_per_col: dict[str, Decimal] = {}
        # Sales amount per column
        self.sales_per_col: dict[str, Decimal] = {}
    
    def run(self) -> list[ReportPage]:
        """Main pipeline. Return list of ReportPage."""
        self._build_column_tree()
        self._build_position_rows()
        self._collect_amounts()
        self._compute_ratios()
        self._filter_columns()
        return self._paginate()
    
    # -------------------------------------------------------------------------
    # Step 1: Build column tree (DFS)
    # -------------------------------------------------------------------------
    
    def _build_column_tree(self) -> None:
        """
        Build column list tu cay Profit Center Group hierarchy.
        
        Tuong duong ABAP CREATE_TREESUB_PRCTR_RTN.
        
        ABAP logic (recursive):
        1. Loop VALCOUNT lan -> append cac PC direct (theo VALUES_TAB order)
        2. Recursive xuong sub-groups -> moi sub-group tu append leaves + summary
        3. Append summary cua group hien tai (col_code = SETNAME, KHONG _TOTAL suffix)
        
        Tat ca groups DEU duoc append summary (bao gom root). Filter mode 
        RDA1/2/3 thuc hien o display phase (_filter_columns):
          - RDA1 (All): giu het - leaves va group summaries xen ke
          - RDA2 (Groups only): chi giu group summaries
          - RDA3 (1st level): chi giu group summaries level <= 1
        """
        root = self.hierarchy['root']
        self.all_columns = []
        # ABAP build tat ca cot, filter o phase sau (giong PRCGTREE_TAB)
        self._abap_treesub(root, level=0, parent_code='')
    
    def _abap_treesub(self, group_name: str, level: int, parent_code: str) -> None:
        """
        ABAP CREATE_TREESUB_PRCTR_RTN - recursive build all columns.
        
        Theo ABAP source:
          DO VALCOUNT TIMES.
            READ VALUES_TAB INDEX WKG-INDEX.
            SELECT_CEPC_RTN -> expand interval thanh PCs (sort ASC, dedup)
            LOOP AT CEPC_TAB: APPEND PRCGTREE_REC (PC column).
          ENDDO.
          
          " Recursive sub-groups (read NODES_TAB tiep)
          DO. PAR-COUNTS = PAR-COUNTS + 1.
            IF HIERLEVEL > LEVELPR: PERFORM CREATE_TREESUB_PRCTR_RTN (recurse).
            ELSEIF HIERLEVEL <= LEVEL: EXIT.
          ENDDO.
          
          " Append summary cua group hien tai
          PRCGTREE_RECL-SETNAME = WKL-GROUPNAME.
          APPEND PRCGTREE_RECL.
        """
        descriptions = self.hierarchy.get('descriptions', {})
        leaves = self.hierarchy.get('leaves', {}).get(group_name, [])
        children = self.hierarchy.get('children', {}).get(group_name, [])
        
        # DEBUG: log hierarchy structure tu thuc te
        log.info(
            f"ABAP_TREESUB group='{group_name}' level={level} "
            f"intervals={len(leaves)} children={len(children)}"
        )
        if leaves and len(leaves) <= 20:
            log.info(f"  intervals: {leaves}")
        if children and len(children) <= 20:
            log.info(f"  children: {children}")
        
        # Step 1: Direct PCs (leaves) cua group nay
        # ABAP: DO VALCOUNT TIMES + SELECT_CEPC_RTN + APPEND PRCGTREE_REC
        # User rule:
        #   - Group KHONG co sub-groups: sort A->Z (vd PCV)
        #   - Group CO sub-groups: giu LINEID order (vd PSNV2)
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
                is_group=False,  # leaf PC, KHONG phai group summary
                member_prctrs=[prctr],
            ))
        
        # Step 2: Recursive sub-groups (moi sub-group tu append leaves + summary)
        # ABAP: DO ... IF HIERLEVEL > LEVELPR: PERFORM ... recurse
        for child_group in children:
            self._abap_treesub(
                child_group,
                level=level + 1,
                parent_code=group_name,
            )
        
        # Step 3: Append summary cua group hien tai
        # ABAP: PRCGTREE_RECL-SETNAME = WKL-GROUPNAME; APPEND PRCGTREE_RECL.
        # col_code = group_name (giong SAP, KHONG _TOTAL suffix)
        # col_text = description tu NODES_TAB-DESCRIPT
        # NHUNG: trong WRITE_LIST_RTN, NODES_TAB duoc tra cuu theo
        #        (GROUPNAME, HIERLEVEL) -> ta dung descriptions[group_name]
        group_members = self._collect_all_pcs_under(group_name)
        group_desc = descriptions.get(group_name, group_name)
        self.all_columns.append(ColumnInfo(
            col_code=group_name,
            col_text=group_desc,
            level=level,
            parent_code=parent_code,
            is_group=True,  # group summary column
            member_prctrs=group_members,
        ))
    
    def _expand_leaves(self, leaves: list[tuple[str, str]],
                       sort_alphabetical: bool = False) -> list[str]:
        """
        Expand list of (valfrom, valto) intervals -> list of individual PRCTRs.
        
        Tuong duong ABAP SELECT_CEPC_RTN: query CEPC WHERE PRCTR BETWEEN valfrom AND valto.
        
        Logic theo user requirement:
          - Group KHONG co sub-groups (sort_alphabetical=True): sort A->Z
            Vi du PCV (67 EQ intervals, no children) -> AAB00, AABP0, AAC00...
          - Group CO sub-groups (sort_alphabetical=False): giu LINEID order
            Vi du PSNV2 (6 EQ intervals + 26 children): XAA00, AGA00, AEB00, XBB00, BSV00, AIR00
        
        Range intervals (VALOPTION=BT): luon sort alphabetical trong range
        (ABAP: SORT CEPC_TAB BY PRCTR ASCENDING).
        
        Returns: list of PRCTRs (10-char raw).
        """
        result: list[str] = []
        seen: set[str] = set()
        
        for valfrom, valto in leaves:
            vf = valfrom.strip()
            vt = (valto or vf).strip()
            
            if vf == vt:
                # Single value
                if vf in self.all_pcs_in_kokrs and vf not in seen:
                    result.append(vf)
                    seen.add(vf)
            else:
                # Range: nhieu PCs trong [vf..vt] - sort alphabetical trong range
                pcs_in_range = sorted(
                    pc for pc in self.all_pcs_in_kokrs if vf <= pc <= vt
                )
                for pc in pcs_in_range:
                    if pc not in seen:
                        result.append(pc)
                        seen.add(pc)
        
        # Apply sort A->Z neu group khong co sub-groups
        if sort_alphabetical:
            result = sorted(result)
        
        return result
        return result
    
    def _collect_all_pcs_under(self, group_name: str) -> list[str]:
        """Lay tat ca PRCTR thuoc group nay (truc tiep + thua ke), giu thu tu."""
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
    
    # -------------------------------------------------------------------------
    # Step 2: Build position rows from FS Version
    # -------------------------------------------------------------------------
    
    def _build_position_rows(self) -> None:
        """
        Filter FS Version: chi giu nodes type='P' (Position) trong subtree '4XXX-9XXX'.
        
        Tuong duong ABAP CREATE_TREEINFO_VERSN_RTN:
            - Walk NODE_TAB
            - WKL-CHKFLG: True khi vao subtree '4XXX-9XXX'
            - WHEN 'P' -> append FINSVER_REC
            - WHEN 'A','G' -> save but not display
            - Sau cung: SORT INDEX DESCENDING -> reverse order
            - Sau khi load, check SUM='X' via FI_BS_POS_GET_INFO -> giu Position
              co SUMME flag tren MASTER FS Version
        
        Display order theo SAP:
            - SAP hien thi tu A000 (Production amount) -> S99Z-00 (Profit before Taxes)
            - Khong phai pre-order (parent truoc) cung khong phai post-order
            - SAP dung ABAP SORT INDEX DESCENDING -> nodes co INDEX lon nhat hien thi truoc
            - Trong FAGL_011PC, INDEX (=ID) cua A000 lon hon X99Z-00 (subtotal cha)
            - Tuc la INDEX DESC = leaf truoc, parent (subtotal cao) sau
        """
        nodes = self.tree.nodes
        
        # ABAP logic: traverse + flag subtree
        in_target_subtree = False
        positions_raw: list[tuple[int, FSNodeInfo]] = []  # (index_in_walk, node)
        
        for i, node in enumerate(nodes):
            # Off the subject - SAP root node
            if node.tlevel == 1 and node.node_type == 'R':
                continue
            
            group_str = (node.group or '').strip()
            
            # Switch flag: vao/ra subtree '4XXX-9XXX'
            if node.tlevel == 2 and node.node_type == 'P':
                if group_str.startswith(PL_CONTAINER_NAME_PREFIX):
                    in_target_subtree = True
                    continue
                else:
                    in_target_subtree = False
            
            if not in_target_subtree:
                continue
            
            # Chi giu Position nodes
            if node.node_type == 'P':
                # Loai bo container/LINE nodes: SAP dung naming convention
                # 'xxxZ-ZZ' (vd 'A000-ZZ', 'D99Z-ZZ') cho LINE separator nodes
                # khong phai data row.
                text_upper = (node.text or '').strip().upper()
                if group_str.endswith('-ZZ') or group_str.endswith('-ZZZ'):
                    continue
                if text_upper == 'LINE':
                    continue
                positions_raw.append((i, node))
        
        # SAP display order: details TRUOC, subtotal SAU.
        # Pattern: 'B000-00', 'B100-00', ..., 'B400-00', 'B99Z-00' (Material costs SUBTOTAL)
        # Sort ASCII theo versvalue tu dong dat:
        #   - leaf 'B000-00' < 'B100-00' < 'B300-00' < 'B310-00' < 'B400-00' < 'B99Z-00'
        #     (vi '0' < '9' va '0' < 'Z' theo ASCII)
        #   - 'A' < 'B' < 'C' ... < 'S' < 'X'
        #   - 'X99Z-00' (P/L after Taxes) dung CUOI cung
        # 
        # ABAP SORT INDEX duoc dung trong logic NOI BO (roll-up bottom-up),
        # KHONG phai display order. SAP display thuc su theo ALPHABETICAL.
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
    
    # -------------------------------------------------------------------------
    # Step 3: Collect amounts from GLPCT
    # -------------------------------------------------------------------------
    
    def _collect_amounts(self) -> None:
        """
        Aggregate GLPCT amounts vao cells theo:
          - column (col_code)
          - position row (versvalue tu FS Version)
        
        2 loai amounts:
          - HSL (account amounts) - for normal Position rows
          - MSL (production qty) - for Position row matching p_grp (default 'A000')
        
        Roll-up:
          - GL Account RACCT -> BILKT (via SKA1)
          - BILKT -> POS_INDEX (via FS Version parent chain)
        """
        p = self.params
        
        # Build lookup: bilkt -> list of position rows containing it
        # FS Version: Position 'P' co range RACCT (vd 4102000000-4108999999),
        # va Position chua sub-Position (recursive). Ta can roll-up RACCT/BILKT
        # vao TAT CA ancestor Position rows.
        bilkt_to_positions = self._build_bilkt_to_position_map()
        
        # Index PC -> list of columns chua PC (de roll-up amount)
        pc_to_columns = self._build_pc_to_column_map()
        
        # Find position row cho Production Group (PA-P_GRP)
        production_pos = None
        for pos in self.position_rows:
            if pos.versvalue == p.p_grp:
                production_pos = pos
                break
        if production_pos is None:
            log.warning(f"ZFV0012: Production group {p.p_grp} not found in FS Version")
        
        # Find position row cho Sales Group (PA-S_GRP)
        sales_pos = None
        for pos in self.position_rows:
            if pos.versvalue == p.s_grp:
                sales_pos = pos
                break
        if sales_pos is None:
            log.warning(f"ZFV0012: Sales group {p.s_grp} not found in FS Version")
        
        # Loop GLPCT rows
        for row in self.glpct_rows:
            prctr = row['RPRCTR']
            racct = row['RACCT']
            stagr = row['STAGR']
            amount_hsl = row['AMOUNT_HSL']
            amount_msl = row['AMOUNT_MSL']
            
            cols_containing_pc = pc_to_columns.get(prctr, [])
            if not cols_containing_pc:
                continue
            
            # CASE 1: Production Amount (STAGR = PA-STAGR)
            if stagr == p.stagr:
                # MSL amount -> Production group row
                if production_pos is not None and amount_msl != 0:
                    for col_code in cols_containing_pc:
                        key = (col_code, production_pos.index)
                        cell = self.cell_data.setdefault(key, CellData())
                        cell.amount += amount_msl
                continue
            
            # CASE 2: HSL Amount (regular accounting amount)
            if amount_hsl == 0:
                continue
            
            # Convert RACCT -> BILKT
            bilkt = self.kstar_to_bilkt.get(racct, '')
            if not bilkt:
                continue
            
            # Find all position rows containing this BILKT (via FS Version subtree)
            positions = bilkt_to_positions.get(bilkt, [])
            if not positions:
                continue
            
            # Roll-up amount to: all (col, position) cells
            for col_code in cols_containing_pc:
                for pos in positions:
                    key = (col_code, pos.index)
                    cell = self.cell_data.setdefault(key, CellData())
                    cell.amount += amount_hsl
        
        # Compute Production/Sales totals per column (for ratio)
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
        """
        Build map: bilkt (G/L Account or Group Account) -> list of Position rows.
        
        Mot BILKT thuoc 1 Account interval; Account interval thuoc 1 Position;
        Position co the la con cua Position khac. Amount cua BILKT phai cong
        vao TAT CA ancestor Positions.
        
        Logic: 
        - Walk FS Version nodes in order
        - Maintain stack of Position parents
        - Khi gap Account interval 'A': cac BILKT trong [racct, racct_to] thuoc
          stack hien tai
        - Khi gap G/L 'G': cung tuong tu
        """
        nodes = self.tree.nodes
        
        # Build set of bilkts co data
        bilkts_with_data: set[str] = set()
        for row in self.glpct_rows:
            racct = row['RACCT']
            bilkt = self.kstar_to_bilkt.get(racct, '')
            if bilkt:
                bilkts_with_data.add(bilkt)
        
        # Build versvalue -> PositionRow lookup
        versvalue_to_pos: dict[str, PositionRow] = {}
        for pos in self.position_rows:
            versvalue_to_pos[pos.versvalue] = pos
        
        # Walk FS Version with stack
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
                # Pop stack until top has tlevel < current
                while position_stack and position_stack[-1].tlevel >= node.tlevel:
                    position_stack.pop()
                # Push current
                pos = versvalue_to_pos.get(group_str)
                if pos:
                    position_stack.append(pos)
            
            elif node.node_type == 'A':
                # Account interval [racct, racct_to]
                rfrom = node.racct or ''
                rto = node.racct_to or rfrom
                if not rfrom:
                    continue
                # Find all bilkts in [rfrom, rto]
                for bilkt in bilkts_with_data:
                    if rfrom <= bilkt <= rto:
                        result.setdefault(bilkt, []).extend(position_stack)
            
            elif node.node_type == 'G':
                # Single G/L
                racct = node.racct or ''
                if racct in bilkts_with_data:
                    result.setdefault(racct, []).extend(position_stack)
        
        # Dedupe each list (1 bilkt co the duplicate khi traverse)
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
        """Build map: PRCTR -> list of col_codes containing it."""
        result: dict[str, list[str]] = {}
        for col in self.all_columns:
            for pc in col.member_prctrs:
                result.setdefault(pc, []).append(col.col_code)
        return result
    
    # -------------------------------------------------------------------------
    # Step 4: Compute ratios
    # -------------------------------------------------------------------------
    
    def _compute_ratios(self) -> None:
        """
        Compute ratio cho moi cell.
        
        Tuong duong ABAP CALC_RATIO_RTN:
            IF VERSVALUE+0(1) IN ('A','B','C','D'):
                ratio = amount / Production * 100
            ELSE:
                ratio = amount / Sales * 100 * -1
        """
        for (col_code, pos_idx), cell in self.cell_data.items():
            if cell.amount == 0:
                continue
            
            # Find versvalue cua position row
            if pos_idx >= len(self.position_rows):
                continue
            pos = self.position_rows[pos_idx]
            
            first_char = pos.versvalue[:1].upper() if pos.versvalue else ''
            
            if first_char in ('A', 'B', 'C', 'D'):
                # Production-related: ratio = amount / Production * 100
                production = self.production_per_col.get(col_code, Decimal('0'))
                if production != 0:
                    cell.ratio = cell.amount / production * Decimal('100')
            else:
                # Other: ratio = amount / Sales * -100
                sales = self.sales_per_col.get(col_code, Decimal('0'))
                if sales != 0:
                    cell.ratio = cell.amount / sales * Decimal('100') * Decimal('-1')
    
    # -------------------------------------------------------------------------
    # Step 5: Filter columns theo display mode + hide zero
    # -------------------------------------------------------------------------
    
    def _filter_columns(self) -> None:
        """
        Filter columns theo display mode (RDA1/2/3) va hide_zero_pc.
        
        Theo ABAP WRITE_LIST_CTL_RTN:
          IF NOT PA-RDA1 IS INITIAL.       " All - keep everything
            .
          ELSEIF NOT PA-RDA2 IS INITIAL.   " Only groups
            CHECK PRCGTREE_REC-SETNAME <> SPACE.
          ELSEIF NOT PA-RDA3 IS INITIAL.   " 1st level groups
            CHECK PRCGTREE_REC-LEVEL   <= 1.
            CHECK PRCGTREE_REC-SETNAME <> SPACE.
          ENDIF.
          
          IF NOT PRCGTREE_REC-VALFROM IS INITIAL.   " is leaf PC
            IF NOT PA-ZEROX IS INITIAL.
              LOOP REC3_TAB WHERE INDEX = ...
                EXIT.
              ENDLOOP.
              CHECK SY-SUBRC = 0.
            ENDIF.
          ENDIF.
        
        Map:
          - is_group=True  <=> SETNAME <> SPACE (group summary column)
          - is_group=False <=> VALFROM <> SPACE (leaf PC column)
        """
        p = self.params
        filtered = []
        
        for col in self.all_columns:
            # ABAP: Filter theo display mode
            if p.display_mode == DISPLAY_MODE_GROUPS_ONLY:
                # RDA2: chi giu group summaries
                if not col.is_group:
                    continue
            elif p.display_mode == DISPLAY_MODE_LEVEL1:
                # RDA3: chi giu group summaries level <= 1
                if not col.is_group:
                    continue
                if col.level > 1:
                    continue
            # RDA1 (ALL): giu het - khong filter mode
            
            # ABAP: hide_zero_pc CHI ap dung cho leaf PCs (VALFROM <> SPACE)
            # Group summary KHONG bi filter boi hide_zero_pc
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
    
    # -------------------------------------------------------------------------
    # Step 6: Paginate
    # -------------------------------------------------------------------------
    
    def _paginate(self) -> list[ReportPage]:
        """Split columns into pages of LMAX columns."""
        pages: list[ReportPage] = []
        
        if not self.all_columns:
            return pages
        
        n = len(self.all_columns)
        for page_start in range(0, n, COLUMNS_PER_PAGE):
            page_cols = self.all_columns[page_start:page_start + COLUMNS_PER_PAGE]
            
            # Build rows for this page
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
    """
    Main report class. Workflow:
      1. fetch_data() - lay tat ca raw data tu SAP
      2. process_data() - aggregate qua IncreaseDecreaseAggregator
      3. context.data -> IncreaseDecreaseData
      4. render via Renderer
    """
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
        
        # Period label
        if p.monat_from == p.monat_to:
            period_label = f'Fiscal Year {p.gjahr}  Period {p.monat_from:02d}'
        else:
            period_label = (
                f'Fiscal Year {p.gjahr}  Period '
                f'{p.monat_from:02d}-{p.monat_to:02d}'
            )
        self.context.metadata['period_label'] = period_label
        
        # Fiscal period to (for CEPC validity)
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
        """Calendar month tuong ung monat_to (fiscal period)."""
        m = ((self.fiscal_calendar_cls.fiscal_start_month - 1 + p.monat_to)
             % 12) + 1
        return m
    
    def _calendar_month_from(self, p: IncreaseDecreaseParams) -> int:
        m = ((self.fiscal_calendar_cls.fiscal_start_month - 1 + p.monat_from)
             % 12) + 1
        return m
    
    def _calendar_year(self, p: IncreaseDecreaseParams) -> int:
        """Calendar year tuong ung monat_to."""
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
        from reports.sap_client import (
            SAPClient,
            get_tka02_kokrs, load_profit_center_hierarchy,
            get_glpct_full_data, get_cepct_data, get_cepc_for_groups,
            get_ska1_bilkt,
        )
        from reports.core import SKATService, T011Service
        
        p = self.params
        bukrs_group = p.bukrs_group or p.bukrs
        
        with SAPClient() as sap:
            # 1. Company info
            self._company_info = CompanyInfoService.get(sap, p.bukrs)
            self.context.metadata['company'] = self._company_info
            
            # 2. Get KOKRS for BUKRS (for amount queries)
            kokrs_amount = get_tka02_kokrs(sap, p.bukrs)
            
            # 3. Get KOKRS for BUKRS_GROUP (for Profit Center Group hierarchy)
            if bukrs_group == p.bukrs:
                kokrs_group = kokrs_amount
            else:
                kokrs_group = get_tka02_kokrs(sap, bukrs_group)
            
            # 4. Load Profit Center Group hierarchy
            hierarchy = load_profit_center_hierarchy(
                sap=sap,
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
            glpct_rows = get_glpct_full_data(
                sap=sap,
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
            
            # 5b. Load CEPC master (tat ca PCs trong KOKRS, validity period).
            # SAP hien thi TAT CA PCs thuoc group (ke ca khong co data).
            # Tu CEPC, ta co master list de _expand_leaves dung khi build cot.
            first_day_str = self.context.metadata['first_day'].strftime('%Y%m%d')
            last_day_str = self.context.metadata['last_day'].strftime('%Y%m%d')
            cepc_master = get_cepc_for_groups(
                sap=sap,
                kokrs=kokrs_group,
                valid_from=first_day_str,
                valid_to=last_day_str,
            )
            all_pcs_in_kokrs = sorted({r['PRCTR'] for r in cepc_master if r.get('PRCTR')})
            log.info(f"ZFV0012: CEPC master loaded {len(all_pcs_in_kokrs)} PCs in KOKRS={kokrs_group}")
            
            # 6. CEPCT - Profit Center names (load cho TAT CA PCs trong KOKRS, khong chi PCs co data)
            datbi_min = self.context.metadata['last_day'].strftime('%Y%m%d')
            cepct_rows = get_cepct_data(
                sap=sap,
                kokrs=kokrs_group,
                prctr_list=all_pcs_in_kokrs,
                datbi_min=datbi_min,
                spras='E',
            )
            # Build PRCTR -> KTEXT (latest DATBI)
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
            kstar_to_bilkt = get_ska1_bilkt(
                sap=sap, ktopl=p.ktopl, saknr_list=unique_kstars,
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
        
        # Build data structure for renderer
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
# EXCEL RENDERER (don gian giong SAP TSV)
# =============================================================================

class IncreaseDecreaseExcelRenderer(ExcelRendererBase):
    """
    Excel format mo phong layout giong SAP:
      Row 1: 'Account Group' | 'Profit Center / Group' | PC_CODE_1 (merged 2 col) | PC_CODE_2 (merged 2 col) | ...
      Row 2: <empty>         | <empty>                  | PC_NAME_1 (merged 2 col) | PC_NAME_2 (merged 2 col) | ...
      Row 3: <empty>         | <empty>                  | Amount | Ratio (%) | Amount | Ratio (%) | ...
      Row 4+: <position_code>| <position_text>          | <amount> | <ratio>  | ...
    
    Mot column trong source data chiem 2 o Excel: AMOUNT va RATIO (%).
    """
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
        
        data: IncreaseDecreaseData = context.data
        
        if not data.pages:
            ws = workbook.create_sheet(title='No Data')
            ws['A1'] = 'No data found for the selected criteria.'
            return
        
        ws = workbook.create_sheet(title='Increase Decrease (PCA)')
        
        # Build full column list (gop tat ca pages)
        all_columns: list[ColumnInfo] = []
        for page in data.pages:
            for col in page.columns:
                all_columns.append(col)
        
        # Build cell_map: (col_code, position_index) -> CellData
        cell_map: dict[tuple[str, int], CellData] = {}
        for page in data.pages:
            for row in page.rows:
                for col_idx, cell in enumerate(row.cells):
                    col = page.columns[col_idx]
                    if not cell.is_zero:
                        cell_map[(col.col_code, row.position.index)] = cell
        
        # Header styling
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
        
        # ----------- Row 1 & 2 & 3: HEADER -----------
        # Cot A va B (Account Group, Profit Center / Group label)
        c_a1 = ws.cell(row=1, column=1, value='Account Group')
        c_b1 = ws.cell(row=1, column=2, value='Profit Center / Group')
        c_a1.font = header_font; c_a1.fill = header_fill; c_a1.alignment = header_align_left; c_a1.border = thin_border
        c_b1.font = header_font; c_b1.fill = header_fill; c_b1.alignment = header_align_left; c_b1.border = thin_border
        
        # Merge cot A va B qua 3 rows (1,2,3) de tao header lon
        ws.merge_cells(start_row=1, start_column=1, end_row=3, end_column=1)
        ws.merge_cells(start_row=1, start_column=2, end_row=3, end_column=2)
        
        # Moi column source chiem 2 cot Excel
        for c_idx, col in enumerate(all_columns):
            base_col = 3 + c_idx * 2
            
            # Row 1: PC/Group code - MERGE 2 cells
            c_code = ws.cell(row=1, column=base_col, value=col.col_code.strip())
            c_code.font = header_font
            c_code.fill = header_fill
            c_code.alignment = header_align_center
            c_code.border = thin_border
            # Cell ben phai cua merge cung can border
            ws.cell(row=1, column=base_col + 1).border = thin_border
            ws.merge_cells(start_row=1, start_column=base_col,
                          end_row=1, end_column=base_col + 1)
            
            # Row 2: PC/Group name - MERGE 2 cells
            c_name = ws.cell(row=2, column=base_col, value=col.col_text)
            c_name.font = header_font
            c_name.fill = header_fill
            c_name.alignment = header_align_center
            c_name.border = thin_border
            ws.cell(row=2, column=base_col + 1).border = thin_border
            ws.merge_cells(start_row=2, start_column=base_col,
                          end_row=2, end_column=base_col + 1)
            
            # Row 3: 'Amount' | 'Ratio (%)' - 2 cells rieng
            c_amt_h = ws.cell(row=3, column=base_col, value='Amount')
            c_amt_h.font = header_font; c_amt_h.fill = header_fill
            c_amt_h.alignment = header_align_center; c_amt_h.border = thin_border
            c_rat_h = ws.cell(row=3, column=base_col + 1, value='Ratio (%)')
            c_rat_h.font = header_font; c_rat_h.fill = header_fill
            c_rat_h.alignment = header_align_center; c_rat_h.border = thin_border
        
        # Row height
        ws.row_dimensions[1].height = 18
        ws.row_dimensions[2].height = 28  # 2 lines for long names
        ws.row_dimensions[3].height = 16
        
        # ----------- Row 4+: DATA -----------
        # Position rows (data) - lay tu page 0 (rows giong nhau moi page)
        positions = [row.position for row in data.pages[0].rows]
        
        for r_offset, pos in enumerate(positions):
            r_idx = 4 + r_offset
            
            # Cot A: position code
            c_code = ws.cell(row=r_idx, column=1, value=pos.versvalue)
            c_code.alignment = Alignment(horizontal='left', vertical='top')
            
            # Cot B: position text
            c_text = ws.cell(row=r_idx, column=2, value=pos.keytxt)
            c_text.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            
            # Bold + background cho subtotal rows
            if pos.is_subtotal:
                subtotal_fill = PatternFill('solid', start_color='D9E7F5')
                c_code.font = Font(bold=True)
                c_text.font = Font(bold=True)
                c_code.fill = subtotal_fill
                c_text.fill = subtotal_fill
            
            # Data cells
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
                
                # Bold + bg cho subtotal
                if pos.is_subtotal:
                    subtotal_fill = PatternFill('solid', start_color='D9E7F5')
                    c_amt.font = Font(bold=True)
                    c_rat.font = Font(bold=True)
                    c_amt.fill = subtotal_fill
                    c_rat.fill = subtotal_fill
        
        # ----------- Column widths -----------
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 38
        for c_idx in range(len(all_columns)):
            base_col = 3 + c_idx * 2
            ws.column_dimensions[get_column_letter(base_col)].width = 14
            ws.column_dimensions[get_column_letter(base_col + 1)].width = 9
        
        # ----------- Freeze panes -----------
        # Freeze 3 header rows + 2 first cols (A, B)
        ws.freeze_panes = ws.cell(row=4, column=3)
    
    @staticmethod
    def _col_letter(col_idx: int) -> str:
        """Convert column index (1-based) to letter (A, B, ..., Z, AA, ...)."""
        from openpyxl.utils import get_column_letter
        return get_column_letter(col_idx)
