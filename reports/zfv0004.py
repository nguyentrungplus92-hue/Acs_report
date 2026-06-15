"""
=============================================================================
  ZFV0004 - Print Document Report (port từ ABAP ZRFV0004)
=============================================================================

Báo cáo In Chứng Từ - in từng phiếu kế toán với chi tiết line items.

Khác biệt với ZFV0001-3:
  - Source: BKPF (header) + BSEG (items)
  - Output: 1 selection ra NHIỀU documents, mỗi document = 1+ pages
  - Selection: Range filters cho BELNR, BLART, BUDAT, CPUDT, USNAM
  - Layout: Header (doc type, no, date, currency, rate) + Item table 
    + Footer (totals + 4 signature boxes)
  - Pad blank rows: KHÔNG (chỉ hiển thị actual rows)

Logic ABAP:
  GET_DOC_DATA: SELECT * FROM BSEG → ON CHANGE OF BELNR → đọc BKPF
  CAL_STATISTIC: tính SVALU (debit), HVALU (credit), WTOTAL (foreign)
  DISPLAY_DATA: mỗi document → multi-page với PM_LINES items/page
=============================================================================
"""
from __future__ import annotations
import logging
from dataclasses import dataclass, field
from datetime import datetime, date
from decimal import Decimal

from django import forms

from reports.core import (
    BaseReport,
    ReportContext,
    ExcelRendererBase,
    CompanyInfoService,
    SKATService,
    T011Service,
    BKPFService,
    BSEGService,
    T003TService,
    PartnerNameService,
    DocumentItemData,
    DocumentHeaderData,
    parse_sap_date,
    date_to_sap_str,
    ValidationError,
    MasterDataNotFoundError,
)
from reports.sap_client import SAPClient


log = logging.getLogger(__name__)


# =============================================================================
# CONSTANTS
# =============================================================================

# Default Chart of Accounts
DEFAULT_KTOPL = 'PCV'

# Lines per page (10-20 theo ABAP)
DEFAULT_LINES_PER_PAGE = 20
MIN_LINES_PER_PAGE = 10
MAX_LINES_PER_PAGE = 20

# KOART codes (Account Type)
KOART_CUSTOMER = 'D'   # Customer
KOART_VENDOR = 'K'     # Vendor
KOART_ASSET = 'A'      # Asset
KOART_GL = 'S'         # G/L Account
KOART_MATERIAL = 'M'   # Material

# Currencies KHONG co decimal (CURDEC = 0 trong TCURX)
# SAP RFC_READ_TABLE tu dong format WRBTR voi 2 decimals (default),
# nen voi VND/JPY (CURDEC = 0) value bi chia 100 → can multiply 100 de phuc hoi.
# Vi du: VND amount thuc 79,563,455 → SAP tra ve string '795634.55'
#        → cau MULTIPLY 100 sau khi parse → 79,563,455 (raw value)
ZERO_DECIMAL_CURRENCIES = {'VND', 'JPY'}

# Note ve KURSF (exchange rate):
# SAP UI hien thi raw KURSF tu BKPF, va direction (direct/indirect) duoc danh dau
# bang sign cua KURSF:
#   - Positive KURSF (vd 26.26800): direct quotation (foreign.000 per local)
#   - Negative KURSF (vd -0.038070): indirect quotation (encoded bang trailing '-')
# Logic ZFV0004:
#   - Dung raw KURSF tu BKPF lam default (giu nguyen direction goc cua document)
#   - Chi compute lai tu WRBTR/DMBTR khi raw KURSF bi overflow ('*' indicator)
#     do RFC_READ_TABLE limit field width (DEC 9.5 = 9 chars). Vd JPY 159.12000-
#     (10 chars) bi truncate thanh '*9.12000-' (9 chars) → can compute tu items.
# Display: dung filter `money_abs` de luon hien positive (giong SAP UI).


# =============================================================================
# DATACLASSES
# =============================================================================

@dataclass
class PrintDocParams:
    """Tham so dau vao."""
    bukrs: str
    gjahr: int
    
    # Range filters
    belnr_from: str = ''
    belnr_to: str = ''
    blart_from: str = ''
    blart_to: str = ''
    budat_from: date | None = None
    budat_to: date | None = None
    cpudt_from: date | None = None
    cpudt_to: date | None = None
    usnam_from: str = ''
    usnam_to: str = ''
    
    # Output
    lines_per_page: int = DEFAULT_LINES_PER_PAGE
    ktopl: str = DEFAULT_KTOPL
    print_date_stamp: bool = False


@dataclass
class PrintDocPage:
    """1 physical page cua 1 document."""
    document: 'PrintDocOutput'   # ref to parent
    page_num: int                # 1, 2, 3...
    items: list[DocumentItemData] = field(default_factory=list)
    is_last_page: bool = False   # Show footer (totals + signatures)
    # Offset cho cot STT (No) - lien tuc trong 1 document
    # vd page 1: offset=0 (STT 1-20), page 2: offset=20 (STT 21-...)
    # Template dung: {{ forloop.counter|add:page.display_no_offset }}
    display_no_offset: int = 0


@dataclass
class PrintDocOutput:
    """Document with all pages computed."""
    header: DocumentHeaderData
    pages: list[PrintDocPage] = field(default_factory=list)
    
    @property
    def total_pages(self) -> int:
        return len(self.pages)


@dataclass
class PrintDocData:
    """Toan bo data cho template render."""
    company_code: str = ''
    company_name: str = ''
    currency: str = ''         # Local currency
    fiscal_year: int = 0
    
    # Documents (each with pages)
    documents: list[PrintDocOutput] = field(default_factory=list)
    
    # Misc
    print_date: str = ''
    has_data: bool = True
    error_message: str = ''


# =============================================================================
# DJANGO FORM
# =============================================================================

class PrintDocParamsForm(forms.Form):
    """Form input cho Print Document Report."""
    
    bukrs = forms.CharField(
        label='Company Code',
        max_length=4,
        initial='V010',
        widget=forms.TextInput(attrs={'placeholder': 'V010'}),
    )
    gjahr = forms.IntegerField(
        label='Fiscal Year',
        min_value=2000,
        max_value=2099,
        initial=datetime.now().year,
    )
    
    # BELNR range
    belnr_from = forms.CharField(
        label='Document No (from)', max_length=10, required=False,
        widget=forms.TextInput(attrs={'placeholder': '0000000000'}),
    )
    belnr_to = forms.CharField(
        label='Document No (to)', max_length=10, required=False,
        widget=forms.TextInput(attrs={'placeholder': '9999999999'}),
    )
    
    # BLART range
    blart_from = forms.CharField(
        label='Doc Type (from)', max_length=2, required=False,
        widget=forms.TextInput(attrs={'placeholder': 'vd: SA, KR, DR, AB...'}),
    )
    blart_to = forms.CharField(
        label='Doc Type (to)', max_length=2, required=False,
    )
    
    # BUDAT range
    budat_from = forms.DateField(
        label='Posting Date (from)', required=False,
        widget=forms.DateInput(attrs={'type': 'date'}),
    )
    budat_to = forms.DateField(
        label='Posting Date (to)', required=False,
        widget=forms.DateInput(attrs={'type': 'date'}),
    )
    
    # CPUDT range
    cpudt_from = forms.DateField(
        label='Entry Date (from)', required=False,
        widget=forms.DateInput(attrs={'type': 'date'}),
    )
    cpudt_to = forms.DateField(
        label='Entry Date (to)', required=False,
        widget=forms.DateInput(attrs={'type': 'date'}),
    )
    
    # USNAM range
    usnam_from = forms.CharField(
        label='User (from)', max_length=12, required=False,
    )
    usnam_to = forms.CharField(
        label='User (to)', max_length=12, required=False,
    )
    
    # Output
    lines_per_page = forms.IntegerField(
        label='Lines per Page',
        min_value=MIN_LINES_PER_PAGE,
        max_value=MAX_LINES_PER_PAGE,
        initial=DEFAULT_LINES_PER_PAGE,
        help_text=f'{MIN_LINES_PER_PAGE}-{MAX_LINES_PER_PAGE} lines/page',
    )
    ktopl = forms.CharField(
        label='Chart of Accounts',
        max_length=4,
        initial=DEFAULT_KTOPL,
    )
    print_date_stamp = forms.BooleanField(
        label='Date stamp on Report',
        required=False,
        initial=False,
    )
    
    # =========================================================================
    # FIELD-LEVEL CLEAN METHODS - Auto uppercase (giong SAP GUI behavior)
    # =========================================================================
    # SAP GUI tu dong upper-case input cho cac field text (BUKRS, BLART, USNAM,
    # BELNR, KTOPL...). De data nhat quan voi SAP, chung ta cleanup tu dong
    # tai backend du user nhap chu hoa hay thuong.
    
    @staticmethod
    def _to_upper(value: str) -> str:
        """Helper: strip + uppercase."""
        return (value or '').strip().upper()
    
    @staticmethod
    def _pad_belnr(value: str) -> str:
        """
        Helper: pad BELNR ben trai voi '0' den 10 chars (SAP CHAR 10 convention).
        
        Vi du:
            '100000186' → '0100000186'
            '186'       → '0000000186'
            '0100000186'→ '0100000186' (giu nguyen)
            ''          → '' (rong → khong pad)
        
        SAP behavior: BELNR la CHAR(10), khi user nhap thieu so 0 dau,
        SAP GUI tu dong pad. Web cung can mimic behavior nay de user
        co the nhap '186' va van match document '0000000186'.
        """
        v = (value or '').strip()
        if not v:
            return ''
        return v.zfill(10)
    
    def clean_bukrs(self):
        return self._to_upper(self.cleaned_data.get('bukrs', ''))
    
    def clean_belnr_from(self):
        # Strip + pad zero ben trai (BELNR la CHAR 10)
        return self._pad_belnr(self.cleaned_data.get('belnr_from', ''))
    
    def clean_belnr_to(self):
        return self._pad_belnr(self.cleaned_data.get('belnr_to', ''))
    
    def clean_blart_from(self):
        return self._to_upper(self.cleaned_data.get('blart_from', ''))
    
    def clean_blart_to(self):
        return self._to_upper(self.cleaned_data.get('blart_to', ''))
    
    def clean_usnam_from(self):
        return self._to_upper(self.cleaned_data.get('usnam_from', ''))
    
    def clean_usnam_to(self):
        return self._to_upper(self.cleaned_data.get('usnam_to', ''))
    
    def clean_ktopl(self):
        return self._to_upper(self.cleaned_data.get('ktopl', ''))
    
    def clean(self):
        cleaned = super().clean()
        
        # Validate ranges
        for low_key, hi_key, label in [
            ('belnr_from', 'belnr_to', 'Document No'),
            ('blart_from', 'blart_to', 'Doc Type'),
            ('budat_from', 'budat_to', 'Posting Date'),
            ('cpudt_from', 'cpudt_to', 'Entry Date'),
            ('usnam_from', 'usnam_to', 'User'),
        ]:
            low = cleaned.get(low_key)
            hi = cleaned.get(hi_key)
            if low and hi and low > hi:
                raise forms.ValidationError(
                    f"{label}: 'from' phải <= 'to'"
                )
        
        return cleaned


# =============================================================================
# AGGREGATOR - core logic
# =============================================================================

class PrintDocAggregator:
    """
    Aggregator cho Print Document Report.
    
    Logic theo ABAP:
    1. GET_DOC_DATA: BKPF (filter) + BSEG (items)
    2. Lookup TXT50 cho accounts (SKAT)
    3. Lookup NAME1 cho Customer/Vendor/Asset
    4. CAL_STATISTIC: assemble DocumentHeaderData voi items
    5. DISPLAY_DATA: split moi document thanh nhieu physical pages
    """
    
    def __init__(
        self,
        params: PrintDocParams,
        bkpf_rows: list[dict],
        bseg_rows: list[dict],
        doctype_texts: dict[str, str],
        account_texts: dict[str, str],
        customer_names: dict[str, str],
        vendor_names: dict[str, str],
        asset_names: dict[tuple[str, str], str],
        local_currency: str = '',
    ):
        self.params = params
        self.bkpf_rows = bkpf_rows
        self.bseg_rows = bseg_rows
        self.doctype_texts = doctype_texts
        self.account_texts = account_texts
        self.customer_names = customer_names
        self.vendor_names = vendor_names
        self.asset_names = asset_names
        self.local_currency = local_currency  # Vd 'USD' cho V010
    
    def build_documents(self) -> list[PrintDocOutput]:
        """Build danh sach documents voi pages."""
        # 1. Group BSEG items theo BELNR
        items_by_belnr: dict[str, list[dict]] = {}
        for item in self.bseg_rows:
            belnr = item.get('BELNR', '').strip()
            if belnr:
                items_by_belnr.setdefault(belnr, []).append(item)
        
        # 2. Sort BKPF by BELNR
        sorted_bkpf = sorted(self.bkpf_rows, key=lambda r: r.get('BELNR', ''))
        
        # 3. Build documents
        result = []
        for bkpf in sorted_bkpf:
            belnr = bkpf.get('BELNR', '').strip()
            items_raw = items_by_belnr.get(belnr, [])
            if not items_raw:
                continue
            
            # Build header
            header = self._build_header(bkpf, items_raw)
            
            # Split items thanh pages
            doc = PrintDocOutput(header=header, pages=[])
            chunks = self._chunk_items(header.items)
            
            # Tinh display_no_offset cho moi page:
            # Page 1: offset = 0 (STT bat dau tu 1)
            # Page 2: offset = len(chunks[0]) (vd 20 → STT bat dau tu 21)
            # Page 3: offset = len(chunks[0]) + len(chunks[1])
            cumulative_offset = 0
            for i, chunk in enumerate(chunks):
                page = PrintDocPage(
                    document=doc,
                    page_num=i + 1,
                    items=chunk,
                    is_last_page=(i == len(chunks) - 1),
                    display_no_offset=cumulative_offset,
                )
                doc.pages.append(page)
                cumulative_offset += len(chunk)
            
            result.append(doc)
        
        return result
    
    def _build_header(
        self, bkpf: dict, items_raw: list[dict],
    ) -> DocumentHeaderData:
        """Build DocumentHeaderData with items."""
        belnr = bkpf.get('BELNR', '').strip()
        blart = bkpf.get('BLART', '').strip()
        waers = bkpf.get('WAERS', '').strip()
        
        # Format BLTXT: 'SA(G/L account document)'
        ltext = self.doctype_texts.get(blart, '')
        bltxt = f"{blart}({ltext})" if ltext else blart
        
        # Build items
        items = []
        # Sort BSEG items theo BUZEI
        items_raw_sorted = sorted(items_raw, key=lambda r: int(r.get('BUZEI', '0') or '0'))
        
        for raw in items_raw_sorted:
            # FIX: pass document currency de _build_item co the multiply 100 cho VND/JPY
            item = self._build_item(raw, doc_currency=waers)
            items.append(item)
        
        # KURSF logic:
        # - Default: dung raw KURSF tu BKPF (giu nguyen direction goc cua document)
        # - Compute lai tu items CHI khi raw bi overflow ('*' indicator)
        # 
        # SAP UI hien thi voi quy tac dau '/' THEO MAGNITUDE (do lon):
        #   Doc 142 VND: KURSF = 26.26800 (rate >= 1, direct)   → '/26.26800' (CO '/')
        #   Doc 149 VND: KURSF = 26.25900 (rate >= 1, direct)   → '/26.25900' (CO '/')
        #   Doc 151 VND: KURSF = 0.03808 (rate < 1, indirect)   → '0.03808'   (KHONG '/')
        #   Doc 176 VND: KURSF = 0.03807 (rate < 1, indirect)   → '0.03807'   (KHONG '/')
        #   Doc 140 JPY: overflow → computed 159.12000 (>= 1)   → '/159.12000' (CO '/')
        # 
        # Logic show '/': |kursf| >= 1 (apply cho ca raw va computed case)
        raw_kursf_str = bkpf.get('_KURSF_RAW', '')
        has_overflow = '*' in raw_kursf_str
        parsed_raw = bkpf.get('KURSF', Decimal('0'))
        
        if has_overflow:
            # Overflow case (vd JPY 159.12000- → '*9.12000-'): compute tu items
            computed_kursf = self._compute_kursf_from_items(items, waers)
            if computed_kursf is not None:
                kursf = computed_kursf
            else:
                # Ultimate fallback: parsed raw value (truncated nhung tot hon 0)
                kursf = parsed_raw
        else:
            # Khong overflow → dung raw KURSF
            kursf = parsed_raw
        
        # Show '/' khi |rate| >= 1 (apply cho ca raw va computed case)
        kursf_show_slash = abs(kursf) >= 1
        
        return DocumentHeaderData(
            blart=blart,
            bldat=parse_sap_date(bkpf.get('BLDAT', '')),
            budat=parse_sap_date(bkpf.get('BUDAT', '')),
            belnr=belnr,
            usnam=bkpf.get('USNAM', '').strip(),
            waers=waers,
            kursf=kursf,
            bltxt=bltxt,
            items=items,
            kursf_show_slash=kursf_show_slash,
        )
    
    def _compute_kursf_from_items(
        self,
        items: list[DocumentItemData],
        doc_currency: str,
    ) -> Decimal | None:
        """
        Tinh KURSF (exchange rate) tu BSEG items khi raw KURSF bi overflow.
        
        Chi duoc goi cho overflow case (vd JPY 159.12000- bi truncate '*9.12000-'),
        nen logic don gian: dung DIRECT quotation (foreign per 1 local).
        
        Math: KURSF = WRBTR (foreign) / DMBTR (local)
        
        Cho VND/JPY (zero-decimal currencies), WRBTR da duoc multiply 100 trong
        _build_item de phuc hoi raw value tu SAP RFC.
        
        Returns:
            Decimal voi 5 decimal places, hoac None neu khong tinh duoc.
        
        Vi du:
            JPY doc 0100000140 (overflow case):
              raw KURSF: '*9.12000-' (overflow → khong dung duoc)
              WRBTR = 18,874,194 JPY (sau fix * 100)
              DMBTR = 118,616.10 USD
              → KURSF = 18874194 / 118616.10 = 159.12000 ✓ (khop SAP)
        
        Note: Voi VND non-overflow case (vd doc 142 = 26.26800 hay doc 176 = -0.03807),
        helper nay KHONG duoc goi - logic _build_header dung raw KURSF tu BKPF.
        """
        # Same currency → rate = 1
        if not doc_currency or not self.local_currency:
            return None
        if doc_currency == self.local_currency:
            return Decimal('1')
        
        # Tim item dau tien co ca WRBTR va DMBTR != 0
        for item in items:
            wrbtr = item.wrbtr
            dmbtr = item.dmbtr
            if not (wrbtr and dmbtr and dmbtr != 0):
                continue
            
            # DIRECT quotation: rate = WRBTR / DMBTR (foreign per 1 local)
            rate = abs(wrbtr / dmbtr)
            
            # Round to 5 decimals (KURSF DEC(9,5))
            return rate.quantize(Decimal('0.00001'))
        
        # Khong co item nao co du data
        return None
    
    def _build_item(self, raw: dict, doc_currency: str = '') -> DocumentItemData:
        """
        Build DocumentItemData.
        
        Args:
            raw: BSEG row dict
            doc_currency: Document currency tu BKPF (de fix VND/JPY decimal issue)
        
        FIX cho VND/JPY:
            SAP RFC_READ_TABLE tu dong format WRBTR voi 2 decimal (default).
            Voi VND/JPY (CURDEC=0), value bi chia 100 → can multiply 100 de
            phuc hoi raw value.
            
            Vd: VND amount thuc 79,563,455
                → SAP tra ve string '795634.55'  (chia 100 vi gia su 2 decimal)
                → _parse_decimal → Decimal('795634.55')
                → Multiply 100 → Decimal('79563455')  CORRECT
            
            DMBTR (local currency = USD trong V010 case) KHONG can multiply
            vi local currency luon la USD (2 decimal).
        """
        koart = raw.get('KOART', '').strip()
        hkont = raw.get('HKONT', '').strip()
        
        # Lookup TXT50
        txt50 = self.account_texts.get(hkont, '')
        
        # Lookup NAME1 dua tren KOART
        name1 = ''
        if koart == KOART_CUSTOMER:
            kunnr = raw.get('KUNNR', '').strip()
            if kunnr:
                name1 = self.customer_names.get(kunnr, '')
        elif koart == KOART_VENDOR:
            lifnr = raw.get('LIFNR', '').strip()
            if lifnr:
                name1 = self.vendor_names.get(lifnr, '')
        elif koart == KOART_ASSET:
            anln1 = raw.get('ANLN1', '').strip()
            anln2 = raw.get('ANLN2', '').strip()
            if anln1:
                name1 = self.asset_names.get((anln1, anln2), '')
        
        # WRBTR (document currency) - co the can multiply 100 cho VND/JPY
        wrbtr = raw.get('WRBTR', Decimal('0'))
        if doc_currency in ZERO_DECIMAL_CURRENCIES:
            wrbtr = wrbtr * 100
        
        # DMBTR (local currency) - LUON la USD trong V010 case → giu nguyen
        dmbtr = raw.get('DMBTR', Decimal('0'))
        
        return DocumentItemData(
            buzei=int(raw.get('BUZEI', '0') or '0'),
            sgtxt=raw.get('SGTXT', '').strip(),
            hkont=hkont,
            txt50=txt50,
            name1=name1,
            kostl=raw.get('KOSTL', '').strip(),
            shkzg=raw.get('SHKZG', '').strip(),
            wrbtr=wrbtr,
            dmbtr=dmbtr,
        )
    
    def _chunk_items(
        self, items: list[DocumentItemData],
    ) -> list[list[DocumentItemData]]:
        """Chia items thanh chunks theo lines_per_page."""
        if not items:
            return []
        
        chunks = []
        n = len(items)
        per_page = self.params.lines_per_page
        
        i = 0
        while i < n:
            chunks.append(items[i:i + per_page])
            i += per_page
        
        return chunks


# =============================================================================
# REPORT CLASS
# =============================================================================

class ZFV0004Report(BaseReport):
    """Print Document Report - port tu ABAP ZRFV0004."""
    
    name = 'Print Document'
    program_id = 'ZFV0004'
    
    def validate(self) -> None:
        params: PrintDocParams = self.params
        
        if not params.bukrs:
            raise ValidationError('bukrs', "Company Code không được để trống.")
        if not (2000 <= params.gjahr <= 2099):
            raise ValidationError('gjahr', f"Year invalid: {params.gjahr}")
        
        if not (MIN_LINES_PER_PAGE <= params.lines_per_page <= MAX_LINES_PER_PAGE):
            raise ValidationError(
                'lines_per_page',
                f"Lines per page phải từ {MIN_LINES_PER_PAGE}-{MAX_LINES_PER_PAGE}"
            )
        
        # SAFETY: Yeu cau it nhat 1 filter de tranh load toan bo nam (hang ngan documents)
        has_filter = (
            params.belnr_from or params.belnr_to or
            params.blart_from or params.blart_to or
            params.budat_from or params.budat_to or
            params.cpudt_from or params.cpudt_to or
            params.usnam_from or params.usnam_to
        )
        if not has_filter:
            raise ValidationError(
                'filters',
                "Cần điền ít nhất 1 filter (Document No / Doc Type / Posting Date / "
                "Entry Date / User) để tránh load quá nhiều dữ liệu."
            )
    
    def fetch_data(self) -> dict:
        params: PrintDocParams = self.params
        
        with SAPClient() as sap:
            # 1. Company info
            company = CompanyInfoService.get(sap, params.bukrs)
            
            # 2. BKPF - document headers (filtered)
            bkpf_rows = BKPFService.get_documents(
                sap_client=sap,
                bukrs=params.bukrs,
                gjahr=params.gjahr,
                belnr_from=params.belnr_from, belnr_to=params.belnr_to,
                blart_from=params.blart_from, blart_to=params.blart_to,
                budat_from=date_to_sap_str(params.budat_from),
                budat_to=date_to_sap_str(params.budat_to),
                cpudt_from=date_to_sap_str(params.cpudt_from),
                cpudt_to=date_to_sap_str(params.cpudt_to),
                usnam_from=params.usnam_from, usnam_to=params.usnam_to,
            )
            log.info(f"BKPF loaded {len(bkpf_rows)} documents")
            
            if not bkpf_rows:
                return {
                    'company': company,
                    'bkpf_rows': [],
                    'bseg_rows': [],
                    'doctype_texts': {},
                    'account_texts': {},
                    'customer_names': {},
                    'vendor_names': {},
                    'asset_names': {},
                }
            
            # 3. BSEG - items cho cac documents
            belnr_list = [r['BELNR'].strip() for r in bkpf_rows]
            bseg_rows = BSEGService.get_items(
                sap_client=sap,
                bukrs=params.bukrs,
                gjahr=params.gjahr,
                belnr_list=belnr_list,
            )
            log.info(f"BSEG loaded {len(bseg_rows)} items")
            
            # 4. Doc type texts
            doctype_texts = T003TService.get_doctype_texts(sap, spras='E')
            
            # 5. Account texts (SKAT)
            accounts_in_use = list(set(
                r.get('HKONT', '').strip() 
                for r in bseg_rows 
                if r.get('HKONT', '').strip()
            ))
            account_texts = {}
            if accounts_in_use:
                account_texts = SKATService.get_account_texts(
                    sap, ktopl=params.ktopl, accounts=accounts_in_use, spras='E'
                )
                log.info(f"SKAT loaded {len(account_texts)} account texts")
            
            # 6. Lookup partner names
            kunnr_list = list(set(
                r.get('KUNNR', '').strip() 
                for r in bseg_rows
                if r.get('KOART', '').strip() == KOART_CUSTOMER
                and r.get('KUNNR', '').strip()
            ))
            lifnr_list = list(set(
                r.get('LIFNR', '').strip() 
                for r in bseg_rows
                if r.get('KOART', '').strip() == KOART_VENDOR
                and r.get('LIFNR', '').strip()
            ))
            asset_keys = list(set(
                (r.get('ANLN1', '').strip(), r.get('ANLN2', '').strip())
                for r in bseg_rows
                if r.get('KOART', '').strip() == KOART_ASSET
                and r.get('ANLN1', '').strip()
            ))
            
            customer_names = PartnerNameService.get_customer_names(sap, kunnr_list)
            vendor_names = PartnerNameService.get_vendor_names(sap, lifnr_list)
            asset_names = PartnerNameService.get_asset_names(sap, params.bukrs, asset_keys)
            
            log.info(
                f"Partners: {len(customer_names)} customers, "
                f"{len(vendor_names)} vendors, {len(asset_names)} assets"
            )
        
        return {
            'company': company,
            'bkpf_rows': bkpf_rows,
            'bseg_rows': bseg_rows,
            'doctype_texts': doctype_texts,
            'account_texts': account_texts,
            'customer_names': customer_names,
            'vendor_names': vendor_names,
            'asset_names': asset_names,
        }
    
    def process_data(self, raw_data: dict) -> PrintDocData:
        params: PrintDocParams = self.params
        company = raw_data['company']
        
        # Build documents (with pages)
        if not raw_data['bkpf_rows']:
            return PrintDocData(
                company_code=company.bukrs,
                company_name=company.name,
                currency=company.waers,
                fiscal_year=params.gjahr,
                documents=[],
                has_data=False,
                error_message='Không tìm thấy chứng từ nào với điều kiện đã chọn.',
            )
        
        aggregator = PrintDocAggregator(
            params=params,
            bkpf_rows=raw_data['bkpf_rows'],
            bseg_rows=raw_data['bseg_rows'],
            doctype_texts=raw_data['doctype_texts'],
            account_texts=raw_data['account_texts'],
            customer_names=raw_data['customer_names'],
            vendor_names=raw_data['vendor_names'],
            asset_names=raw_data['asset_names'],
            local_currency=company.waers,  # Vd 'USD' cho V010
        )
        documents = aggregator.build_documents()
        
        print_date = datetime.now().strftime('%d/%m/%Y') if params.print_date_stamp else ''
        
        return PrintDocData(
            company_code=company.bukrs,
            company_name=company.name,
            currency=company.waers,
            fiscal_year=params.gjahr,
            documents=documents,
            print_date=print_date,
            has_data=bool(documents),
        )


# =============================================================================
# EXCEL RENDERER
# =============================================================================

class PrintDocExcelRenderer(ExcelRendererBase):
    """Render Print Document Report ra Excel."""
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        
        data: PrintDocData = context.data
        
        if not data.has_data:
            ws = workbook.create_sheet(title='Empty')
            ws.cell(row=1, column=1, value=data.error_message)
            return
        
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
        
        # 1 sheet cho moi document
        for doc_idx, doc in enumerate(data.documents, start=1):
            sheet_name = f"Doc_{doc.header.belnr[-10:]}"  # last 10 chars of BELNR
            ws = workbook.create_sheet(title=sheet_name)
            
            # Document header info
            ws.cell(row=1, column=1, value=f"{data.company_code} {data.company_name}").font = Font(bold=True, size=12)
            ws.cell(row=2, column=1, value="Document Print").font = Font(italic=True)
            
            row_idx = 4
            info_cells = [
                ('Doc Type:', doc.header.bltxt),
                ('Doc No:', doc.header.belnr),
                ('Doc Date:', doc.header.bldat.strftime('%d/%m/%Y') if doc.header.bldat else ''),
                ('Posting Date:', doc.header.budat.strftime('%d/%m/%Y') if doc.header.budat else ''),
                ('Currency:', doc.header.waers),
                ('Rate:', float(doc.header.kursf) if doc.header.kursf else ''),
                ('User:', doc.header.usnam),
            ]
            for label, value in info_cells:
                ws.cell(row=row_idx, column=1, value=label).font = Font(bold=True)
                ws.cell(row=row_idx, column=2, value=value)
                row_idx += 1
            
            row_idx += 1  # blank row
            
            # Item table headers
            headers = [
                'BUZEI', 'Text', 'Account', 'Account Description',
                'Partner / Asset Name', 'Cost Center',
                f'Amount ({doc.header.waers})',
                f'Debit ({data.currency})', f'Credit ({data.currency})',
            ]
            for col_idx, h in enumerate(headers, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=h)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center
                cell.border = thin_border
            
            # Items (all from doc.header.items)
            for item in doc.header.items:
                row_idx += 1
                ws.cell(row=row_idx, column=1, value=item.buzei).alignment = center
                ws.cell(row=row_idx, column=2, value=item.sgtxt).alignment = left
                ws.cell(row=row_idx, column=3, value=item.hkont).alignment = left
                ws.cell(row=row_idx, column=4, value=item.txt50).alignment = left
                ws.cell(row=row_idx, column=5, value=item.name1).alignment = left
                ws.cell(row=row_idx, column=6, value=item.kostl).alignment = left
                
                wrbtr = float(item.signed_wrbtr) if item.signed_wrbtr else None
                c = ws.cell(row=row_idx, column=7, value=wrbtr)
                c.number_format = '#,##0.00;-#,##0.00'
                c.alignment = right
                
                debit = float(item.amount_debit) if item.amount_debit else None
                c = ws.cell(row=row_idx, column=8, value=debit)
                c.number_format = '#,##0.00;-#,##0.00'
                c.alignment = right
                
                credit = float(item.amount_credit) if item.amount_credit else None
                c = ws.cell(row=row_idx, column=9, value=credit)
                c.number_format = '#,##0.00;-#,##0.00'
                c.alignment = right
            
            # Totals row
            row_idx += 1
            ws.cell(row=row_idx, column=1, value='TOTAL').font = Font(bold=True)
            
            total_wrbtr = float(doc.header.total_wrbtr) if doc.header.total_wrbtr else None
            c = ws.cell(row=row_idx, column=7, value=total_wrbtr)
            c.number_format = '#,##0.00;-#,##0.00'
            c.alignment = right
            c.font = Font(bold=True)
            
            total_debit = float(doc.header.total_debit) if doc.header.total_debit else None
            c = ws.cell(row=row_idx, column=8, value=total_debit)
            c.number_format = '#,##0.00;-#,##0.00'
            c.alignment = right
            c.font = Font(bold=True)
            
            total_credit = float(doc.header.total_credit) if doc.header.total_credit else None
            c = ws.cell(row=row_idx, column=9, value=total_credit)
            c.number_format = '#,##0.00;-#,##0.00'
            c.alignment = right
            c.font = Font(bold=True)
            
            # Column widths
            ws.column_dimensions['A'].width = 8
            ws.column_dimensions['B'].width = 30
            ws.column_dimensions['C'].width = 13
            ws.column_dimensions['D'].width = 35
            ws.column_dimensions['E'].width = 35
            ws.column_dimensions['F'].width = 12
            ws.column_dimensions['G'].width = 18
            ws.column_dimensions['H'].width = 18
            ws.column_dimensions['I'].width = 18
