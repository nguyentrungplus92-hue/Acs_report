"""
=============================================================================
  ZFV0002 - Profit and Loss Report
=============================================================================

Port từ ABAP ZRFV0002 (Tcode ZFV002).

2 modes:
  - Monthly Report (PA-OUTA): Báo cáo tháng - 2 cột số
      AMOUNTA = số tiền tháng hiện tại
      AMOUNTB = tổng từ đầu kỳ đến tháng hiện tại
  
  - Fiscal Year-end Report (PA-OUTB): Báo cáo cả năm - 3 cột số
      AMOUNTC = First half  (Apr-Sep, period 1-6)
      AMOUNTA = Second half (Oct-Mar, period 7-12)
      AMOUNTB = Fiscal year (Apr-Mar, period 1-12)
      *** CHỈ chạy được khi tháng = 3 (cuối năm tài chính Nhật) ***

2 nguồn data:
  - GLT0: Số dư account-based (cho hầu hết Position)
  - GLPCT: Production Amount từ Profit Center (cho Group = '000')

Cấu trúc file (giống pattern zfv0001.py):
  1. DATA CLASSES & FORM
  2. AGGREGATOR  - logic xử lý cây FS Version + tính toán
  3. RENDERERS   - Excel renderer (HTML/PDF dùng từ core)
  4. REPORT      - ZFV0002Report (subclass of BaseReport)
=============================================================================
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from typing import TypedDict

from django import forms

from reports.core import (
    BaseReport,
    CompanyInfo,
    CompanyInfoService,
    CEPCService,
    ExcelRendererBase,
    FSNodeInfo,
    FSVersionService,
    FSVersionTree,
    GLT0Aggregator,
    GLT0QueryParams,
    GLPCTAggregator,
    GLPCTQueryParams,
    HTMLRenderer,
    JapaneseFiscalCalendar,
    PDFRenderer,
    PLAmounts,
    Renderer,
    ReportContext,
    ValidationError,
    NODE_TYPE_ACCOUNT_INTERVAL,
    NODE_TYPE_GL_ACCOUNT,
    NODE_TYPE_POSITION,
)


# =============================================================================
# 1. DATA CLASSES & FORM
# =============================================================================

# Constants
PAGE_PL = 3                           # Page index của P&L trong FS Version
GROUP_PRODUCTION_AMOUNT = '000'       # Group đặc biệt lấy từ GLPCT
BLANK_KEY = 'ZZZZ'
BLANK_TEXT = 'DUMMY'

MODE_MONTHLY = 'M'      # Monthly Report (PA-OUTA)
MODE_YEAR_END = 'Y'     # Fiscal Year-end Report (PA-OUTB)


@dataclass
class PLParams:
    """
    Tham số P&L Report (typed version của PA-* fields trong ZRFV0002).
    """
    bukrs: str
    year: int
    month: int
    versn: str
    mode: str = MODE_MONTHLY                              # 'M' hoặc 'Y'
    business_areas: list[str] = field(default_factory=list)
    print_date_stamp: bool = False
    
    # Group cho Production Amount (từ GLPCT)
    pa_group: str = GROUP_PRODUCTION_AMOUNT
    
    # GLT0 params
    rldnr: str = '00'
    rrcty: str = '0'
    rvers: str = '001'
    rpmax: str = '016'
    
    # GLPCT params
    rldnr_pc: str = '8A'
    rrcty_pc: str = '0'
    rvers_pc: str = '000'
    stagr: str = 'A000'


@dataclass
class PLLineItem:
    """1 dòng trên P&L Report (tương đương DATA_REC trong ABAP)."""
    sequence: int
    tlevel: int
    group: str
    text: str
    amount_a: Decimal       # Mode M: tháng hiện tại;  Mode Y: Second half
    amount_b: Decimal       # Mode M: tổng đến tháng;   Mode Y: Fiscal year
    amount_c: Decimal       # Mode M: 0 (unused);       Mode Y: First half
    is_blank: bool = False  # Dòng phân cách (ZZZZ/DUMMY)


@dataclass
class PLData:
    """Toàn bộ dữ liệu P&L đã ready để render."""
    company_code: str
    company_name: str
    currency: str
    period_label: str         # vd "April 2026"
    print_date: str
    mode: str                 # 'M' hoặc 'Y'
    column_a_label: str       # Header cột A (vd "April 2026" hoặc "Second half total")
    column_b_label: str       # Header cột B (vd "total" hoặc "Fiscal year total")
    column_c_label: str       # Header cột C (vd "" hoặc "First half total")
    show_column_c: bool       # True nếu mode='Y' (3 cột)
    rows: list[PLLineItem] = field(default_factory=list)


class UserContext(TypedDict, total=False):
    username: str
    display_name: str
    is_admin: bool
    allowed_business_areas: list[str]


class PLParamsForm(forms.Form):
    """Form input cho P&L Report (tương đương SELECTION-SCREEN)."""
    
    MODE_CHOICES = [
        (MODE_MONTHLY, 'Monthly Report'),
        (MODE_YEAR_END, 'Fiscal Year-end Report'),
    ]
    
    bukrs = forms.CharField(
        label='Company Code', max_length=4,
        initial='V010', required=True,
    )
    year = forms.IntegerField(
        label='Year', min_value=1900, max_value=2100,
        initial=date.today().year, required=True,
    )
    month = forms.IntegerField(
        label='Month', min_value=1, max_value=12,
        initial=date.today().month, required=True,
    )
    business_areas = forms.CharField(
        label='Business Areas (comma-separated)', required=False,
        help_text='vd: 0001,0002 - để trống nếu lấy tất cả',
    )
    versn = forms.CharField(
        label='Financial Statement Version', max_length=4,
        initial='PCV1', required=True,
    )
    mode = forms.ChoiceField(
        label='Report mode',
        choices=MODE_CHOICES,
        initial=MODE_MONTHLY,
        widget=forms.RadioSelect,
        required=True,
    )
    print_date_stamp = forms.BooleanField(
        label='Print date stamp', required=False, initial=False,
    )
    pa_group = forms.CharField(
        label='Production Amount group', max_length=4,
        initial=GROUP_PRODUCTION_AMOUNT, required=True,
    )
    
    # GLT0 advanced
    rldnr = forms.CharField(label='Ledger', max_length=2, initial='00', required=True)
    rrcty = forms.CharField(label='Record Type', max_length=1, initial='0', required=True)
    rvers = forms.CharField(label='Version', max_length=3, initial='001', required=True)
    rpmax = forms.CharField(label='Period max', max_length=3, initial='016', required=True)
    
    # GLPCT advanced
    rldnr_pc = forms.CharField(label='PC Ledger', max_length=2, initial='8A', required=True)
    rrcty_pc = forms.CharField(label='PC Record Type', max_length=1, initial='0', required=True)
    rvers_pc = forms.CharField(label='PC Version', max_length=3, initial='000', required=True)
    stagr = forms.CharField(label='Stat. key figure', max_length=4, initial='A000', required=True)

    def clean_business_areas(self):
        raw = self.cleaned_data.get('business_areas', '').strip()
        if not raw:
            return []
        return [ba.strip() for ba in raw.split(',') if ba.strip()]
    
    def clean(self):
        """Validate: Mode 'Y' chỉ chạy được tháng 3."""
        cleaned = super().clean()
        mode = cleaned.get('mode')
        month = cleaned.get('month')
        
        if mode == MODE_YEAR_END and month != 3:
            raise forms.ValidationError(
                "Fiscal Year-end Report chỉ chạy được khi Month = 3 "
                "(cuối năm tài chính Nhật)."
            )
        
        return cleaned


# =============================================================================
# 2. AGGREGATOR - Build P&L data từ FS Version + GLT0 + GLPCT
# =============================================================================

class PLAggregator:
    """
    Service aggregate P&L data.
    
    Tương đương EDIT_DATA_RTN trong ABAP ZRFV0002:
    - Duyệt cây FS Version từ dưới lên
    - Type 'A' / 'G': lấy từ GLT0 → push vào BUFDATA_TAB
    - Type 'P' với GROUP = PA-GROUP ('000'): lấy từ GLPCT (Production Amount)
    - Type 'P' với GROUP <> PA-GROUP: aggregate từ BUFDATA_TAB (con cái)
    """

    def __init__(
        self,
        params: PLParams,
        company: CompanyInfo,
        fs_tree: FSVersionTree,
        glt0: GLT0Aggregator,
        glpct: GLPCTAggregator,
        fiscal_period: int,
    ):
        self.params = params
        self.company = company
        self.fs_tree = fs_tree
        self.glt0 = glt0
        self.glpct = glpct
        self.fiscal_period = fiscal_period      # WKG-MONAT (1-12)
        self.mode = params.mode

    def build_rows(self) -> list[PLLineItem]:
        """
        Build danh sách dòng cho P&L report.
        
        Tương đương EDIT_DATA_RTN trong ABAP ZRFV0002:
            SORT FINSVER_TAB BY INDEX DESCENDING.
            DO. READ TABLE FINSVER_TAB INDEX SY-INDEX.
                ... process bottom-up ...
                APPEND DATA_REC TO DATA_TAB.
            ENDDO.
        → Output thứ tự bottom-up (leaf trước, root sau)
        """
        # CHỈ lấy nodes thuộc Page 3 (P&L: container 4XXX-9XXX)
        # Bỏ qua root container (tlevel <= 2 = "4XXX-9XXX" container) - giống ABAP:
        #   IF NODE_REC-TLEVEL = 1 AND NODE_REC-TYPE = 'R'. CONTINUE.
        #   IF NODE_REC-TLEVEL = 2 AND NODE_REC-TYPE = 'P' ... container marker
        pl_nodes = [
            n for n in self.fs_tree.nodes 
            if n.page_index == PAGE_PL and n.tlevel >= 3
        ]
        
        if not pl_nodes:
            return []
        
        # Buffer chứa các leaf nodes (Account interval) đã tính số dư
        # Tương đương BUFDATA_TAB trong ABAP
        buffer: list[tuple[int, PLAmounts]] = []
        
        # Result rows - APPEND trong loop bottom-up (giống ABAP)
        # → Thứ tự cuối cùng: leaf-level trước, parent-level sau
        result: list[PLLineItem] = []
        
        # Duyệt bottom-up (giống SORT BY INDEX DESCENDING + DO READ INDEX SY-INDEX)
        for node in reversed(pl_nodes):
            
            if node.node_type in (NODE_TYPE_ACCOUNT_INTERVAL, NODE_TYPE_GL_ACCOUNT):
                # Type 'A' hoặc 'G' - lấy từ GLT0
                amounts = self._get_glt0_amounts(node)
                buffer.append((node.tlevel, amounts))
                # Leaf nodes KHÔNG xuất hiện trong report cuối
                # (chỉ contributes vào parent Position)
            
            elif node.node_type == NODE_TYPE_POSITION:
                if node.group == self.params.pa_group:
                    # Group đặc biệt = '000' = Production Amount
                    # → lấy từ GLPCT (không từ children)
                    amounts = self._get_glpct_amounts()
                    row = self._make_row(node, amounts)
                else:
                    # Position thường - aggregate từ children trong buffer
                    amounts = self._aggregate_children(node.tlevel, buffer)
                    row = self._make_row(node, amounts)
                
                # Detect blank line (ZZZZ/DUMMY)
                if row.text == BLANK_TEXT or row.group.startswith(BLANK_KEY):
                    row.is_blank = True
                
                # APPEND ngay (giống ABAP) - thứ tự bottom-up sẽ tự đúng
                result.append(row)
        
        # Filter duplicate display nodes:
        # Trong PCV1, mot so Position duoc dung lam "sub-display" cua Position cha
        # vd: '22.' la sub-display cua '22' (Financial expenditure - Other than interest).
        # SAP ALV report tu dong an cac dong nay; ta detect bang group code 
        # ket thuc bang dau '.' (specific cho PCV1).
        result = [r for r in result if not r.group.rstrip().endswith('.')]
        
        # ABAP: SORT DATA_TAB BY BUKRS GROUP.
        # → Sau khi build xong, sort lại theo group code (000, 01, 03, 10, 11, 20...)
        result.sort(key=lambda r: r.group)
        
        return result

    def _get_glt0_amounts(self, node: FSNodeInfo) -> PLAmounts:
        """Lấy amounts từ GLT0 cho 1 leaf node."""
        if node.racct_to:
            return self.glt0.get_pl_amounts_for_range(
                node.racct, node.racct_to,
                mode=self.mode,
                monat=self.fiscal_period,
            )
        else:
            return self.glt0.get_pl_amounts(
                account=node.racct,
                mode=self.mode,
                monat=self.fiscal_period,
            )

    def _get_glpct_amounts(self) -> PLAmounts:
        """Lấy amounts từ GLPCT (Production Amount)."""
        return self.glpct.get_pl_amounts(
            mode=self.mode,
            monat=self.fiscal_period,
        )

    def _aggregate_children(
        self,
        parent_tlevel: int,
        buffer: list[tuple[int, PLAmounts]],
    ) -> PLAmounts:
        """
        Aggregate children từ buffer.
        
        Logic ABAP:
            DO. READ TABLE BUFDATA_TAB INTO BUFDATA_REC INDEX WKL-INDEX.
                IF BUFDATA_REC-TLEVEL <= FINSVER_REC-TLEVEL.
                    WKL-INDEX = WKL-INDEX + 1. CONTINUE.
                ENDIF.
                ... cộng dồn ...
                DELETE BUFDATA_TAB INDEX WKL-INDEX.
            ENDDO.
        
        → Tóm tắt: lấy tất cả child trong buffer có tlevel > parent_tlevel,
        cộng dồn số tiền, sau đó xóa khỏi buffer.
        """
        amount_a = Decimal('0')
        amount_b = Decimal('0')
        amount_c = Decimal('0')
        
        # Iterate ngược để xóa an toàn
        i = len(buffer) - 1
        while i >= 0:
            tlevel, amounts = buffer[i]
            if tlevel > parent_tlevel:
                amount_a += amounts.amount_a
                amount_b += amounts.amount_b
                amount_c += amounts.amount_c
                buffer.pop(i)
            i -= 1
        
        # Sau khi aggregate, parent CŨNG vào buffer (để cha của parent tính tiếp)
        result = PLAmounts(
            account='',
            amount_a=amount_a,
            amount_b=amount_b,
            amount_c=amount_c,
        )
        buffer.append((parent_tlevel, result))
        
        return result

    def _make_row(self, node: FSNodeInfo, amounts: PLAmounts) -> PLLineItem:
        return PLLineItem(
            sequence=node.index,
            tlevel=node.tlevel,
            group=node.group,
            text=node.text,
            amount_a=amounts.amount_a,
            amount_b=amounts.amount_b,
            amount_c=amounts.amount_c,
        )


# =============================================================================
# 3. EXCEL RENDERER (HTML/PDF dùng renderer từ core)
# =============================================================================

class PLExcelRenderer(ExcelRendererBase):
    """Render P&L ra Excel."""

    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        
        data: PLData = context.data
        ws = workbook.create_sheet(title='P&L')
        
        # Header
        ws['A1'] = 'Profit and Loss'
        ws['A1'].font = Font(name='Tahoma', size=14, bold=True, italic=True)
        ws.merge_cells('A1:E1')
        ws['A1'].alignment = Alignment(horizontal='center')
        
        ws['A2'] = data.period_label
        ws['A2'].font = Font(name='Tahoma', size=11, italic=True)
        ws.merge_cells('A2:E2')
        ws['A2'].alignment = Alignment(horizontal='center')
        
        ws['A3'] = f"{data.company_code}  {data.company_name}"
        ws['A3'].font = Font(name='Tahoma', size=10)
        
        ws['A4'] = f"({data.currency})"
        ws['A4'].font = Font(name='Tahoma', size=10, italic=True)
        
        # Column headers
        thin = Side(border_style='thin', color='999999')
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        
        header_fill = PatternFill('solid', fgColor='DBE5F1')
        header_font = Font(name='Tahoma', size=10, bold=True, color='1F3864')
        
        row = 6
        ws.cell(row=row, column=1, value='Code').fill = header_fill
        ws.cell(row=row, column=2, value='Item').fill = header_fill
        
        if data.show_column_c:
            ws.cell(row=row, column=3, value=data.column_c_label).fill = header_fill
            ws.cell(row=row, column=4, value=data.column_a_label).fill = header_fill
            ws.cell(row=row, column=5, value=data.column_b_label).fill = header_fill
        else:
            ws.cell(row=row, column=3, value=data.column_a_label).fill = header_fill
            ws.cell(row=row, column=4, value=data.column_b_label).fill = header_fill
        
        for col in range(1, 6):
            cell = ws.cell(row=row, column=col)
            cell.font = header_font
            cell.border = border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Data rows
        row += 1
        for line in data.rows:
            if line.is_blank:
                row += 1
                continue
            
            ws.cell(row=row, column=1, value=line.group[:3])
            
            indent = '  ' * max(0, line.tlevel - 3)
            ws.cell(row=row, column=2, value=indent + line.text)
            
            if data.show_column_c:
                ws.cell(row=row, column=3, value=float(line.amount_c) if line.amount_c else None)
                ws.cell(row=row, column=4, value=float(line.amount_a) if line.amount_a else None)
                ws.cell(row=row, column=5, value=float(line.amount_b) if line.amount_b else None)
            else:
                ws.cell(row=row, column=3, value=float(line.amount_a) if line.amount_a else None)
                ws.cell(row=row, column=4, value=float(line.amount_b) if line.amount_b else None)
            
            for col in range(1, 6):
                cell = ws.cell(row=row, column=col)
                cell.font = Font(name='Tahoma', size=9, color='0743AB')
                cell.border = border
                if col >= 3:
                    cell.number_format = '#,##0.00;-#,##0.00'
                    cell.alignment = Alignment(horizontal='right')
            
            row += 1
        
        # Column widths
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 50
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 18
        ws.column_dimensions['E'].width = 18


# =============================================================================
# 4. REPORT - ZFV0002Report (Template Method Pattern)
# =============================================================================

class ZFV0002Report(BaseReport):
    """
    Profit and Loss Report.
    
    Tương đương ZRFV0002 trong ABAP.
    """
    name = 'Profit and Loss'
    program_id = 'ZFV0002'

    def validate(self) -> None:
        """Validate params (tương đương AT SELECTION-SCREEN)."""
        params: PLParams = self.params
        
        if not params.bukrs or len(params.bukrs) > 4:
            raise ValidationError('bukrs', 'Company Code không hợp lệ')
        
        if not 1 <= params.month <= 12:
            raise ValidationError('month', 'Month phải từ 1-12')
        
        if not params.versn:
            raise ValidationError('versn', 'FS Version bắt buộc')
        
        if params.mode not in (MODE_MONTHLY, MODE_YEAR_END):
            raise ValidationError('mode', f'Mode không hợp lệ: {params.mode}')
        
        if params.mode == MODE_YEAR_END and params.month != 3:
            raise ValidationError(
                'month',
                'Fiscal Year-end Report chỉ chạy được khi Month = 3'
            )

    def fetch_data(self) -> dict:
        """
        Lấy data từ SAP qua RFC.
        
        Tương đương SELECT_DB_RTN + KOTEI_GET_RTN.
        """
        from reports.sap_client import SAPClient
        
        params: PLParams = self.params
        
        # Tính fiscal period (FY Nhật)
        fiscal_period = JapaneseFiscalCalendar.to_fiscal_period(
            year=params.year,
            month=params.month,
        )
        
        with SAPClient() as sap:
            # 1. Company info
            company = CompanyInfoService.get(sap, params.bukrs)
            
            # 2. FS Version tree
            fs_tree = FSVersionService(versn=params.versn).load_tree(sap)
            
            # 3. GLT0 - load all year (rpmax='016')
            # Note: ABAP goc KHONG filter RTCUR cho P&L:
            #     SELECT ... FROM GLT0 ...
            #     *AND RTCUR = ... ← COMMENT OUT
            # → KHONG truyen currency filter (de currency='' = lay het)
            glt0 = GLT0Aggregator(
                params=GLT0QueryParams(
                    bukrs=params.bukrs,
                    fiscal_year=fiscal_period.fiscal_year,
                    rldnr=params.rldnr,
                    rrcty=params.rrcty,
                    rvers=params.rvers,
                    rpmax=params.rpmax,
                    business_areas=params.business_areas or None,
                    # currency='' (default) - khong filter, giong ABAP goc
                ),
                through_period=12,    # P&L luôn xét full 12 periods
            )
            glt0.load(sap)
            
            # 4. CEPC + GLPCT
            profit_centers = CEPCService.list_profit_centers(
                sap, kokrs=params.bukrs    # Code ABAP dùng BUKRS làm KOKRS
            )
            
            glpct = GLPCTAggregator(
                params=GLPCTQueryParams(
                    bukrs=params.bukrs,
                    fiscal_year=fiscal_period.fiscal_year,
                    profit_centers=profit_centers,
                    rldnr=params.rldnr_pc,
                    rrcty=params.rrcty_pc,
                    rvers=params.rvers_pc,
                    stagr=params.stagr,
                ),
            )
            glpct.load(sap)
        
        return {
            'company': company,
            'fs_tree': fs_tree,
            'glt0': glt0,
            'glpct': glpct,
            'fiscal_period': fiscal_period,
        }

    def process_data(self, raw_data: dict) -> PLData:
        """
        Aggregate + format data.
        
        Tương đương EDIT_DATA_RTN + WRITE_REPORT_RTN.
        """
        params: PLParams = self.params
        company: CompanyInfo = raw_data['company']
        fiscal_period = raw_data['fiscal_period']
        
        # Build rows qua aggregator
        aggregator = PLAggregator(
            params=params,
            company=company,
            fs_tree=raw_data['fs_tree'],
            glt0=raw_data['glt0'],
            glpct=raw_data['glpct'],
            fiscal_period=fiscal_period.fiscal_period,
        )
        rows = aggregator.build_rows()
        
        # Build period label (vd "April 2026")
        period_label = fiscal_period.first_day.strftime('%B %Y')
        
        # Build column labels theo mode
        if params.mode == MODE_MONTHLY:
            col_a = period_label              # "April 2026"
            col_b = 'total'                   # tổng đến tháng
            col_c = ''
            show_c = False
        else:  # MODE_YEAR_END
            col_a = 'Second half total'       # Oct-Mar
            col_b = 'Fiscal year total'       # Apr-Mar
            col_c = 'First half total'        # Apr-Sep
            show_c = True
        
        # Print date
        print_date = ''
        if params.print_date_stamp:
            print_date = datetime.now().strftime('%d/%m/%Y')
        
        return PLData(
            company_code=company.bukrs,
            company_name=company.name,
            currency=company.waers,
            period_label=period_label,
            print_date=print_date,
            mode=params.mode,
            column_a_label=col_a,
            column_b_label=col_b,
            column_c_label=col_c,
            show_column_c=show_c,
            rows=rows,
        )


# =============================================================================
# Factory helpers
# =============================================================================

def create_html_report(params: PLParams) -> ZFV0002Report:
    """Helper: tạo P&L report render HTML."""
    return ZFV0002Report(
        params=params,
        renderer=HTMLRenderer('reports/zfv0002/report_pl.html'),
    )


def create_pdf_report(params: PLParams) -> ZFV0002Report:
    """Helper: tạo P&L report render PDF."""
    # P&L theo ABAP gốc dùng line-size 170 → portrait không đủ rộng
    # → dùng landscape giống Balance Sheet
    return ZFV0002Report(
        params=params,
        renderer=PDFRenderer('reports/zfv0002/report_pl.html', orientation='Landscape'),
    )


def create_excel_report(params: PLParams) -> ZFV0002Report:
    """Helper: tạo P&L report render Excel."""
    return ZFV0002Report(
        params=params,
        renderer=PLExcelRenderer(),
    )
