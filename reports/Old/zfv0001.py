"""
=============================================================================
  ZFV0001 - Company Balance Sheet
  (Port từ ABAP ZRFV0001)
=============================================================================
"""
from __future__ import annotations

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
    GLT0Aggregator, GLT0QueryParams, AccountBalance,
    CompanyInfoService, CompanyInfo,
    ValidationError,
)


@dataclass
class BalanceSheetParams:
    bukrs: str
    year: int
    month: int
    versn: str
    business_areas: list[str] = field(default_factory=list)
    print_date_stamp: bool = False
    rldnr: str = '00'
    rrcty: str = '0'
    rvers: str = '001'
    rpmax: str = '016'


@dataclass
class BSLineItem:
    page_index: int
    sequence: int
    tlevel: int
    group: str
    text: str
    beginning_balance: Decimal
    closing_balance: Decimal


@dataclass
class BSPageRow:
    page_index: int
    sequence: int
    left: BSLineItem | None = None
    right: BSLineItem | None = None


@dataclass
class BSPage:
    page_index: int
    title: str
    rows: list[BSPageRow] = field(default_factory=list)
    total_label: str = ''
    total_beginning: Decimal = Decimal('0')
    total_closing: Decimal = Decimal('0')


@dataclass
class BalanceSheetData:
    company_code: str
    company_name: str
    currency: str
    period_label: str
    print_date: str
    pages: list[BSPage] = field(default_factory=list)


class UserContext(TypedDict, total=False):
    username: str
    display_name: str
    is_admin: bool
    allowed_business_areas: list[str]


class BalanceSheetParamsForm(forms.Form):
    bukrs = forms.CharField(label='Company Code', max_length=4, initial='V010', required=True)
    year = forms.IntegerField(label='Year', min_value=1900, max_value=2100, initial=date.today().year, required=True)
    month = forms.IntegerField(label='Month', min_value=1, max_value=12, initial=date.today().month, required=True)
    business_areas = forms.CharField(label='Business Areas (comma-separated)', required=False, help_text='vd: 0001,0002 - de trong neu lay tat ca')
    versn = forms.CharField(label='Financial Statement Version', max_length=4, initial='PCV1', required=True)
    print_date_stamp = forms.BooleanField(label='Print date stamp', required=False, initial=False)
    rldnr = forms.CharField(label='Ledger', max_length=2, initial='00', required=True)
    rrcty = forms.CharField(label='Record Type', max_length=1, initial='0', required=True)
    rvers = forms.CharField(label='Version', max_length=3, initial='001', required=True)
    rpmax = forms.CharField(label='Period max', max_length=3, initial='016', required=True)

    def clean_business_areas(self):
        raw = self.cleaned_data.get('business_areas', '').strip()
        if not raw:
            return []
        return [ba.strip() for ba in raw.split(',') if ba.strip()]


# Constants
LINES_PER_PAGE = 25
BLANK_KEY = 'ZZZZ'
PAGE_ASSETS = 1
PAGE_LIAB_EQUITY = 2
NODE_TYPE_POSITION = 'P'
NODE_TYPE_ACCOUNT = 'A'
NODE_TYPE_GL = 'G'


class BalanceSheetAggregator:

    def __init__(self, tree: FSVersionTree, aggregator: GLT0Aggregator, versn: str,
                 company_info: 'CompanyInfo | None' = None,
                 prev_year_aggregator: 'GLT0Aggregator | None' = None):
        self.tree = tree
        self.aggregator = aggregator
        self.versn = versn
        self._company_info = company_info
        self._prev_year_aggregator = prev_year_aggregator
        self._line_items: list[BSLineItem] = []

    def aggregate(self) -> list[BSPage]:
        self._line_items = []
        self._aggregate_via_tree()
        self._add_profit_loss_to_parents()
        return self._build_pages()

    def _aggregate_via_tree(self):
        buffer: list[tuple[AccountBalance, int]] = []

        for node in self.tree.reverse_iter():
            if node.node_type in (NODE_TYPE_ACCOUNT, NODE_TYPE_GL):
                if node.racct_to and node.racct_to != node.racct:
                    balance = self.aggregator.get_balance_for_range(
                        node.racct, node.racct_to
                    )
                else:
                    balance = self.aggregator.get_balance(node.racct)
                buffer.append((balance, node.tlevel))

            elif node.node_type == NODE_TYPE_POSITION:
                position_balance = self._collect_children(buffer, node.tlevel)

                line = BSLineItem(
                    page_index=node.page_index,
                    sequence=node.index,
                    tlevel=node.tlevel,
                    group=node.group,
                    text=node.text,
                    beginning_balance=position_balance.beginning_balance,
                    closing_balance=position_balance.closing_balance,
                )
                self._line_items.append(line)
                buffer.append((position_balance, node.tlevel))

    @staticmethod
    def _collect_children(buffer, parent_tlevel):
        beginning = Decimal('0')
        closing = Decimal('0')

        i = len(buffer) - 1
        while i >= 0:
            balance, tlevel = buffer[i]
            if tlevel > parent_tlevel:
                beginning += balance.beginning_balance
                closing += balance.closing_balance
                buffer.pop(i)
            i -= 1

        return AccountBalance(
            account='',
            beginning_balance=beginning,
            closing_balance=closing,
        )

    DEFAULT_ERGAK = '419'

    def _add_profit_loss_to_parents(self):
        """
        Cong P&L (lai/lo) vao group ERGAK va cac ANCESTOR cua no.
        """
        import logging
        log = logging.getLogger(__name__)
        
        # Log toan bo line items co group bat dau bang '419' hoac '4'
        log.info("=== LINE ITEMS BEFORE _add_profit_loss ===")
        for li in self._line_items:
            if li.group.strip() in ('419', '410', '400', '2XXX-3XXX', '4XXX-9XXX', '0XXX-1XXX'):
                log.info(f"  group='{li.group}', page={li.page_index}, tlevel={li.tlevel}, seq={li.sequence}, A={li.beginning_balance}, B={li.closing_balance}")
        
        # Tinh tong tu Position level 2 (cac container goc cua tree)
        # CHI sum Assets (page=1) va Liab+Equity (page=2), KHONG sum P&L (page=0)
        # Vi trong ABAP, P&L positions khong duoc marked SUM='X' nen khong vao DATA_TAB
        # va khong duoc tinh vao WKL-AMOUNTA_P / WKL-AMOUNTB_P
        total_l2_a = Decimal('0')
        total_l2_b = Decimal('0')
        for li in self._line_items:
            if li.tlevel == 2 and li.page_index in (PAGE_ASSETS, PAGE_LIAB_EQUITY):
                total_l2_a += li.beginning_balance
                total_l2_b += li.closing_balance
                log.info(f"L2 Position (sum): group='{li.group}', tlevel=2, page={li.page_index}, A={li.beginning_balance}, B={li.closing_balance}")
            elif li.tlevel == 2:
                log.info(f"L2 Position (skip P&L): group='{li.group}', tlevel=2, page={li.page_index}, A={li.beginning_balance}, B={li.closing_balance}")
        
        # Multiply -1 nhu ABAP
        amount_a_p = -total_l2_a
        amount_b_p = -total_l2_b
        
        log.info(f"Sum L2: A={total_l2_a}, B={total_l2_b}")
        log.info(f"AMOUNTA_P (* -1) = {amount_a_p}, AMOUNTB_P (* -1) = {amount_b_p}")
        
        if amount_a_p == 0 and amount_b_p == 0:
            log.info("Both amounts = 0, B/S already balanced, skip")
            return
        
        ergak = self.DEFAULT_ERGAK
        
        # Tim ergak position trong tree
        ergak_node = None
        for node in self.tree.nodes:
            if (node.node_type == NODE_TYPE_POSITION 
                and node.group.strip() == ergak):
                ergak_node = node
                break
        
        if ergak_node is None:
            log.warning(f"Khong tim thay ergak={ergak} trong tree")
            return
        
        ergak_index = ergak_node.index
        current_tlevel = ergak_node.tlevel
        log.info(f"ERGAK '{ergak}': index={ergak_index}, tlevel={ergak_node.tlevel}")
        
        # Tim ancestors theo logic ABAP (sorted DESC by index)
        sorted_nodes_desc = sorted(self.tree.nodes, key=lambda n: -n.index)
        
        ancestor_groups_to_add = []
        for node in sorted_nodes_desc:
            if node.node_type in (NODE_TYPE_ACCOUNT, NODE_TYPE_GL):
                continue
            if node.node_type != NODE_TYPE_POSITION:
                continue
            if node.index >= ergak_index:
                continue
            if node.tlevel >= current_tlevel:
                continue
            
            current_tlevel -= 1
            ancestor_groups_to_add.append(node.group.strip())
            log.info(f"Ancestor: group='{node.group}', tlevel={node.tlevel}, new_current_tlevel={current_tlevel}")
        
        target_groups = {ergak} | set(ancestor_groups_to_add)
        log.info(f"Target groups (ergak + ancestors): {sorted(target_groups)}")
        
        for li in self._line_items:
            li_group = li.group.strip().split('-')[0]
            if li_group in target_groups:
                log.info(f"Cong vao {li_group} (page={li.page_index}, tlevel={li.tlevel}, seq={li.sequence}): A+={amount_a_p}, B+={amount_b_p}")
                li.beginning_balance += amount_a_p
                li.closing_balance += amount_b_p
        
        # Log toan bo line items sau khi cong
        log.info("=== LINE ITEMS AFTER _add_profit_loss ===")
        for li in self._line_items:
            if li.group.strip() in ('419', '410', '400', '2XXX-3XXX', '4XXX-9XXX', '0XXX-1XXX'):
                log.info(f"  group='{li.group}', page={li.page_index}, tlevel={li.tlevel}, seq={li.sequence}, A={li.beginning_balance}, B={li.closing_balance}")

    @staticmethod
    def _compute_ancestor_groups(ergak: str) -> set[str]:
        if not ergak or len(ergak) < 2:
            return set()
        
        ancestors = set()
        
        for i in range(len(ergak) - 1, 0, -1):
            prefix = ergak[:i]
            ancestors.add(prefix)
            padded = prefix + '0' * (len(ergak) - i)
            if padded != ergak:
                ancestors.add(padded)
        
        return ancestors

    def _build_pages(self) -> list[BSPage]:
        candidates = [
            li for li in self._line_items
            if li.tlevel >= 3
            and 'ZZZZ' not in li.group.upper()
            and len(li.group.strip()) >= 3
        ]
        
        seen_groups: dict[tuple[int, str], 'BSLineItem'] = {}
        for li in sorted(candidates, key=lambda x: (x.page_index, x.sequence)):
            normalized_group = li.group.strip().split('-')[0]
            key = (li.page_index, normalized_group)
            
            if key in seen_groups:
                existing = seen_groups[key]
                if (existing.closing_balance == 0 
                    and existing.beginning_balance == 0
                    and (li.closing_balance != 0 or li.beginning_balance != 0)):
                    seen_groups[key] = li
                continue
            seen_groups[key] = li
        
        deduped = sorted(seen_groups.values(), key=lambda x: (x.page_index, x.sequence))
        items_to_render = deduped

        currency = self._company_info.waers if self._company_info else ''
        currency_suffix = f'({currency})' if currency else ''

        page_assets = self._build_one_page(
            page_index=PAGE_ASSETS,
            title=f'Assets{currency_suffix}',
            total_label='Assets',
            items=[li for li in items_to_render if li.page_index == PAGE_ASSETS],
        )
        page_liab = self._build_one_page(
            page_index=PAGE_LIAB_EQUITY,
            title=f"Liabilities and Shareholders' Equity{currency_suffix}",
            total_label="Liabilities and Shareholders' Equity",
            items=[li for li in items_to_render if li.page_index == PAGE_LIAB_EQUITY],
        )
        return [page_assets, page_liab]

    def _build_one_page(self, page_index, title, total_label, items):
        rows: list[BSPageRow] = []

        for idx in range(LINES_PER_PAGE):
            left = items[idx] if idx < len(items) else None
            right_idx = idx + LINES_PER_PAGE
            right = items[right_idx] if right_idx < len(items) else None

            if left is None and right is None:
                continue

            rows.append(BSPageRow(
                page_index=page_index, sequence=idx + 1,
                left=left, right=right,
            ))

        if items:
            top_level = min(li.tlevel for li in items)
        else:
            top_level = 3

        total_beginning = sum(
            (li.beginning_balance for li in items
             if li.tlevel == top_level),
            Decimal('0'),
        )
        total_closing = sum(
            (li.closing_balance for li in items
             if li.tlevel == top_level),
            Decimal('0'),
        )

        return BSPage(
            page_index=page_index, title=title, rows=rows,
            total_label=total_label,
            total_beginning=total_beginning, total_closing=total_closing,
        )


MONTH_NAMES_EN = {
    1: 'January',  2: 'February', 3: 'March',     4: 'April',
    5: 'May',      6: 'June',     7: 'July',      8: 'August',
    9: 'September', 10: 'October', 11: 'November', 12: 'December',
}


class BalanceSheetReport(BaseReport[BalanceSheetParams, BalanceSheetData]):
    name = 'Company Balance Sheet'
    program_id = 'ZRFV0001'

    def __init__(self, params, renderer, user_context, fiscal_calendar_cls=JapaneseFiscalCalendar):
        super().__init__(params=params, renderer=renderer)
        self.user_context = user_context
        self.fiscal_calendar_cls = fiscal_calendar_cls
        self._fiscal_period: FiscalPeriod | None = None
        self._company_info: CompanyInfo | None = None

    def validate(self):
        p = self.params
        if not 1 <= p.month <= 12:
            raise ValidationError('month', f'Thang phai tu 1-12, nhan: {p.month}')

        allowed = self.user_context.get('allowed_business_areas', [])
        if allowed and p.business_areas:
            invalid = set(p.business_areas) - set(allowed)
            if invalid:
                raise ValidationError(
                    'business_areas',
                    f'Khong co quyen truy cap Business Areas: {", ".join(invalid)}',
                )

        self._fiscal_period = self.fiscal_calendar_cls.to_fiscal_period(year=p.year, month=p.month)

        self.context.metadata = {
            'fiscal_period': self._fiscal_period,
            'period_label': f'{MONTH_NAMES_EN.get(p.month, p.month)} {p.year}',
            'print_date': date.today().strftime('%d/%m/%Y'),
        }

    def fetch_data(self):
        from reports.sap_client import SAPClient

        with SAPClient() as sap:
            self._company_info = CompanyInfoService.get(sap, self.params.bukrs)
            self.context.metadata['company'] = self._company_info

            fs_service = FSVersionService(self.params.versn)
            tree = fs_service.load_tree(sap)

            # Load GLT0 nam hien tai
            glt0_params = GLT0QueryParams(
                bukrs=self.params.bukrs,
                fiscal_year=self._fiscal_period.fiscal_year,
                rldnr=self.params.rldnr,
                rrcty=self.params.rrcty,
                rvers=self.params.rvers,
                rpmax=self.params.rpmax,
                business_areas=self.params.business_areas or None,
            )
            aggregator = GLT0Aggregator(
                params=glt0_params,
                through_period=self._fiscal_period.fiscal_period,
            )
            aggregator.load(sap)

            # Load GLT0 nam TRUOC de tinh P&L carry-forward
            # SAP convention: Beginning balance Equity 419 = Closing balance 
            # cua P&L (4XXX-9XXX) cua cac nam truoc tich luy lai.
            # Truoc tien thu nam N-1 (year-1), neu khong co data thi bo qua.
            prev_year_aggregator = None
            try:
                prev_glt0_params = GLT0QueryParams(
                    bukrs=self.params.bukrs,
                    fiscal_year=self._fiscal_period.fiscal_year - 1,
                    rldnr=self.params.rldnr,
                    rrcty=self.params.rrcty,
                    rvers=self.params.rvers,
                    rpmax=self.params.rpmax,
                    business_areas=self.params.business_areas or None,
                )
                prev_year_aggregator = GLT0Aggregator(
                    params=prev_glt0_params,
                    through_period=12,  # Lay closing cua 12 thang nam truoc
                )
                prev_year_aggregator.load(sap)
            except Exception as e:
                # Khong co data nam truoc cung khong sao
                import logging
                logging.getLogger(__name__).warning(
                    f"Khong load duoc GLT0 nam truoc: {e}"
                )
                prev_year_aggregator = None

        return tree, aggregator, prev_year_aggregator, self._company_info

    def process_data(self, raw_data):
        tree, aggregator, prev_year_aggregator, company_info = raw_data

        bs_aggregator = BalanceSheetAggregator(
            tree=tree, aggregator=aggregator, versn=self.params.versn,
            company_info=company_info,
            prev_year_aggregator=prev_year_aggregator,
        )
        pages = bs_aggregator.aggregate()

        meta = self.context.metadata
        return BalanceSheetData(
            company_code=company_info.bukrs,
            company_name=company_info.name,
            currency=company_info.waers,
            period_label=meta['period_label'],
            print_date=meta['print_date'] if self.params.print_date_stamp else '',
            pages=pages,
        )


class BalanceSheetExcelRenderer(ExcelRendererBase):
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

        data = context.data

        header_font = Font(bold=True, size=12, name='Tahoma')
        title_font = Font(bold=True, size=14, name='Tahoma')
        default_font = Font(size=10, name='Tahoma')
        thin = Side(border_style="thin", color="333333")
        cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        header_fill = PatternFill("solid", fgColor="E0E0E0")
        total_fill = PatternFill("solid", fgColor="FFFACD")

        for page in data.pages:
            ws = workbook.create_sheet(title=page.title[:31])

            ws['A1'] = 'Balance Sheets'
            ws['A1'].font = title_font
            ws.merge_cells('A1:H1')
            ws['A1'].alignment = Alignment(horizontal='center')

            ws['A2'] = data.period_label
            ws['A2'].font = default_font
            ws.merge_cells('A2:H2')
            ws['A2'].alignment = Alignment(horizontal='center')

            ws['A3'] = f"{data.company_code} - {data.company_name}"
            ws['A3'].font = default_font
            ws.merge_cells('A3:F3')
            ws['G3'] = f"({data.currency})"
            ws['G3'].font = default_font
            ws['G3'].alignment = Alignment(horizontal='right')

            ws['A4'] = page.title
            ws['A4'].font = header_font
            ws.merge_cells('A4:H4')
            ws['A4'].alignment = Alignment(horizontal='center')

            headers = ['Code', 'Item', 'Beginning', 'Closing'] * 2
            for col_idx, h in enumerate(headers, start=1):
                cell = ws.cell(row=6, column=col_idx, value=h)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center')
                cell.border = cell_border

            for row_idx, row in enumerate(page.rows, start=7):
                if row.left:
                    ws.cell(row=row_idx, column=1, value=row.left.group[:3])
                    ws.cell(row=row_idx, column=2, value=row.left.text)
                    ws.cell(row=row_idx, column=3, value=float(row.left.beginning_balance))
                    ws.cell(row=row_idx, column=4, value=float(row.left.closing_balance))
                if row.right:
                    ws.cell(row=row_idx, column=5, value=row.right.group[:3])
                    ws.cell(row=row_idx, column=6, value=row.right.text)
                    ws.cell(row=row_idx, column=7, value=float(row.right.beginning_balance))
                    ws.cell(row=row_idx, column=8, value=float(row.right.closing_balance))

                for col in range(1, 9):
                    cell = ws.cell(row=row_idx, column=col)
                    cell.border = cell_border
                    cell.font = default_font
                    if col in (3, 4, 7, 8):
                        cell.number_format = '#,##0.00'

            total_row = 7 + len(page.rows)
            ws.cell(row=total_row, column=6, value=page.total_label)
            ws.cell(row=total_row, column=7, value=float(page.total_beginning))
            ws.cell(row=total_row, column=8, value=float(page.total_closing))
            for col in range(1, 9):
                cell = ws.cell(row=total_row, column=col)
                cell.fill = total_fill
                cell.font = header_font
                cell.border = cell_border
                if col in (7, 8):
                    cell.number_format = '#,##0.00'

            widths = [8, 35, 15, 15, 8, 35, 15, 15]
            for i, w in enumerate(widths, start=1):
                ws.column_dimensions[chr(64 + i)].width = w

            ws.freeze_panes = 'A7'
