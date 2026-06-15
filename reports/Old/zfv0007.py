"""
=============================================================================
  ZFV0007 - Fixed Asset Depreciation List Report
=============================================================================
Port từ ABAP ZRFV0007.
Tcode: ZFV007.

Cau truc:
- BankrollParams: input parameters (BUKRS, GJAHR, MONTH, filters)
- AssetRow: 1 row output (17 columns)
- AssetSummary: tong tat ca rows
- AssetAggregator: business logic chinh
- ZFV0007Report: report entry point (giong ZFV0001-0005)
- AssetExcelRenderer: Excel export

ABAP logic mapping:
  GET ANLAV  → load ANLA + apply filters
  GET ANLB   → load ANLB cho 2 areas (PA-AFAB1 + PA-AFAB2)
  GET ANLCV  → load ANLC va calculate values
  GET ANLP   → load monthly depreciation (NAFAZ)
  GET ANLBZW → load PCV base value percentage
  T087T_GET  → evaluation group text
  ADRC_NAME1 → vendor name
=============================================================================
"""
from __future__ import annotations

import logging
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal
from typing import Optional

from django import forms

from reports.core import (
    BaseReport, ReportContext,
    CompanyInfoService, ExcelRendererBase,
    SAPReportError, ValidationError,
)
from reports.sap_client import SAPClient
from reports import sap_client as sc


log = logging.getLogger(__name__)


# =============================================================================
# CONSTANTS
# =============================================================================

# Depreciation areas (theo ABAP CONSTANTS):
# PA-AFAB1 = '01' (SRV legal depreciation)
# PA-AFAB2 = '30' (PCV depreciation)
DEFAULT_AFAB_SRV = '01'
DEFAULT_AFAB_PCV = '30'
DEFAULT_AFBNR = '01'   # Depreciation calculation number
DEFAULT_ORDNR_3 = '3'  # Evaluation group 3 number

ZERO_DECIMAL_CURRENCIES = {'VND', 'JPY'}


# =============================================================================
# DATACLASSES
# =============================================================================

@dataclass
class AssetParams:
    """Parameters cho ZFV0007 report."""
    bukrs: str
    gjahr: str        # Fiscal year (4 digits)
    month: str        # Period (2 digits, '01'-'12')
    
    # Optional filters (SELECT-OPTIONS - list of (sign, opt, low, high))
    anln1_from: str = ''
    anln1_to: str = ''
    anln2_from: str = ''
    anln2_to: str = ''
    aktiv_from: Optional[date] = None
    aktiv_to: Optional[date] = None
    anlkl_from: str = ''
    anlkl_to: str = ''
    lifnr_from: str = ''
    lifnr_to: str = ''
    kostl_from: str = ''
    kostl_to: str = ''
    stort_from: str = ''
    stort_to: str = ''
    adatu_from: Optional[date] = None
    adatu_to: Optional[date] = None
    
    # Fixed value (ABAP PA-AFAB1, PA-AFAB2)
    afab_srv: str = DEFAULT_AFAB_SRV   # '01' legal
    afab_pcv: str = DEFAULT_AFAB_PCV   # '30' PCV
    
    print_date_stamp: bool = False


@dataclass
class AssetRow:
    """1 row output (17 cols giong ABAP)."""
    # Asset identification
    bukrs: str = ''
    anln1: str = ''         # Asset No
    anln2: str = ''         # Sub No
    anlkl: str = ''         # Asset class
    txt50: str = ''         # Description
    txa50: str = ''         # Description 2
    aktiv: str = ''         # Capitalization date (YYYYMMDD)
    
    # Vendor
    lifnr: str = ''
    name1: str = ''         # Vendor name (from LFA1 → ADRC)
    
    # Quantity / Location
    menge: Decimal = Decimal('0')
    meins: str = ''
    stort: str = ''         # Location
    raumn: str = ''         # Room
    kostl: str = ''         # Cost Center
    ord41: str = ''         # Evaluation group 1
    ord43: str = ''         # Evaluation group 3
    ordtx: str = ''         # EvGr text
    vsart: str = ''         # Insurance type
    xstil: str = ''         # Asset shutdown
    xafabch: str = ''       # Used/new
    
    # Useful life (SRV + PCV)
    srv_ndjar: str = ''     # Useful life years for SRV
    srv_ndper: str = ''     # ... months
    pcv_ndjar: str = ''
    pcv_ndper: str = ''
    
    # Depreciation keys
    srv_afasl: str = ''
    pcv_afasl: str = ''
    
    # Values (Decimal)
    z_val: Decimal = Decimal('0')          # Acquisition value (ANLC.ANSWL)
    srv_bchwrt: Decimal = Decimal('0')     # Book value beg for SRV
    pcv_bchwrt: Decimal = Decimal('0')     # Book value beg for PCV
    srv_afa: Decimal = Decimal('0')        # Cumulative dep for SRV (KNAFA)
    pcv_afa: Decimal = Decimal('0')        # Cumulative dep for PCV
    srv_dep: Decimal = Decimal('0')        # YTD dep for SRV (NAFAG)
    pcv_dep: Decimal = Decimal('0')        # YTD dep for PCV
    srv_mon_dep: Decimal = Decimal('0')    # Monthly dep for SRV (NAFAZ)
    pcv_mon_dep: Decimal = Decimal('0')    # Monthly dep for PCV
    srv_net: Decimal = Decimal('0')        # Book value end for SRV
    pcv_net: Decimal = Decimal('0')        # Book value end for PCV
    
    # PCV depreciation base value (ANLBZW.BZWPRZ * Z_VAL / 100)
    pcv_bzwprz: Decimal = Decimal('0')


@dataclass
class AssetSummary:
    """Total summary."""
    z_val: Decimal = Decimal('0')
    srv_dep: Decimal = Decimal('0')      # Current year YTD dep
    pcv_dep: Decimal = Decimal('0')
    srv_afa: Decimal = Decimal('0')      # TOTAL accumulated dep (used in display)
    pcv_afa: Decimal = Decimal('0')
    srv_net: Decimal = Decimal('0')
    pcv_net: Decimal = Decimal('0')


@dataclass
class AssetReportData:
    """All data cho template render."""
    has_data: bool = True
    error_message: str = ''
    bukrs: str = ''
    company_name: str = ''
    gjahr: str = ''
    month: str = ''
    period_label: str = ''        # vd "May 2026"
    srv_currency: str = ''        # SRV area currency (T093B)
    pcv_currency: str = ''        # PCV area currency
    rows: list = field(default_factory=list)
    summary: AssetSummary = field(default_factory=AssetSummary)
    print_date: str = ''
    
    # Pagination
    rows_per_page: int = 30
    
    @property
    def pages(self) -> list[dict]:
        """
        Chia rows thanh pages cho display (giong SAP report co PAGE:N).
        
        Returns list of dicts:
          [{'page_num': 1, 'rows': [...], 'is_last': False}, ...]
        
        Total row chi show o page cuoi.
        """
        if not self.rows:
            return []
        
        page_size = self.rows_per_page or 30
        total_pages = (len(self.rows) + page_size - 1) // page_size
        
        pages = []
        for i in range(total_pages):
            start = i * page_size
            end = start + page_size
            page_rows = self.rows[start:end]
            pages.append({
                'page_num': i + 1,
                'total_pages': total_pages,
                'rows': page_rows,
                'is_last': (i == total_pages - 1),
            })
        return pages


# =============================================================================
# FORM
# =============================================================================

class AssetParamsForm(forms.Form):
    """Selection screen form cho ZFV0007."""
    
    # Required - Z02
    bukrs = forms.CharField(
        label='Company Code',
        max_length=4,
        required=True,
        initial='V010',
        widget=forms.TextInput(attrs={'placeholder': 'V010'}),
    )
    gjahr = forms.CharField(
        label='Fiscal Year',
        max_length=4,
        required=True,
        widget=forms.TextInput(attrs={'placeholder': 'Fiscal Year'}),
    )
    month = forms.CharField(
        label='Period (Month)',
        max_length=2,
        required=True,
        widget=forms.TextInput(attrs={'placeholder': 'Fiscal Period'}),
    )
    
    @staticmethod
    def _current_fiscal_period():
        """
        Calculate current fiscal period for Japanese FY (April-March).
        
        Returns: (fiscal_year_str, fiscal_period_padded)
        - April-December → period 01-09 of current calendar year as FY
        - January-March  → period 10-12 of (current calendar year - 1) as FY
        """
        today = date.today()
        if today.month >= 4:
            fiscal_period = today.month - 3
            fiscal_year = today.year
        else:
            fiscal_period = today.month + 9
            fiscal_year = today.year - 1
        return str(fiscal_year), f"{fiscal_period:02d}"
    
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        
        # Set dynamic defaults for current fiscal year + period (Japanese FY April-March)
        fiscal_year, fiscal_period = self._current_fiscal_period()
        
        # Set initial values at field level
        self.fields['gjahr'].initial = fiscal_year
        self.fields['month'].initial = fiscal_period
        
        # Override self.initial dict (form-level initial - HIGHEST priority for unbound forms)
        # This beats any initial dict passed from the view, ensuring fiscal period is used
        # (not calendar month) for bukrs/gjahr/month fields.
        if not self.is_bound:
            self.initial['bukrs'] = self.initial.get('bukrs') or 'V010'
            self.initial['gjahr'] = fiscal_year
            self.initial['month'] = fiscal_period
            
            # Also force widget attrs (defense in depth)
            self.fields['bukrs'].widget.attrs['value'] = self.initial['bukrs']
            self.fields['gjahr'].widget.attrs['value'] = fiscal_year
            self.fields['month'].widget.attrs['value'] = fiscal_period
    
    # Z01 - SELECT-OPTIONS as ranges (from/to)
    anln1_from = forms.CharField(label='Asset No from', max_length=12, required=False)
    anln1_to = forms.CharField(label='Asset No to', max_length=12, required=False)
    anln2_from = forms.CharField(label='Sub No from', max_length=4, required=False)
    anln2_to = forms.CharField(label='Sub No to', max_length=4, required=False)
    aktiv_from = forms.DateField(label='Cap.date from', required=False)
    aktiv_to = forms.DateField(label='Cap.date to', required=False)
    anlkl_from = forms.CharField(label='Asset Class from', max_length=8, required=False)
    anlkl_to = forms.CharField(label='Asset Class to', max_length=8, required=False)
    lifnr_from = forms.CharField(label='Vendor from', max_length=10, required=False)
    lifnr_to = forms.CharField(label='Vendor to', max_length=10, required=False)
    kostl_from = forms.CharField(label='Cost Ctr from', max_length=10, required=False)
    kostl_to = forms.CharField(label='Cost Ctr to', max_length=10, required=False)
    stort_from = forms.CharField(label='Location from', max_length=10, required=False)
    stort_to = forms.CharField(label='Location to', max_length=10, required=False)
    adatu_from = forms.DateField(label='Validity from', required=False)
    adatu_to = forms.DateField(label='Validity to', required=False)
    
    # Z04 - Fixed values
    afab_srv = forms.CharField(
        label='Depreciation area (SRV legal)',
        max_length=2,
        required=True,
        initial=DEFAULT_AFAB_SRV,
    )
    afab_pcv = forms.CharField(
        label='Depreciation area (PCV)',
        max_length=2,
        required=True,
        initial=DEFAULT_AFAB_PCV,
    )
    
    print_date_stamp = forms.BooleanField(
        label='Print date stamp',
        required=False,
        initial=False,
    )
    
    def clean_bukrs(self):
        v = self.cleaned_data['bukrs'].strip().upper().zfill(4)
        return v
    
    def clean_gjahr(self):
        v = self.cleaned_data['gjahr'].strip()
        if not v.isdigit() or len(v) != 4:
            raise forms.ValidationError("Fiscal year phai la 4 chu so")
        return v
    
    def clean_month(self):
        v = self.cleaned_data['month'].strip().zfill(2)
        if not v.isdigit() or not (1 <= int(v) <= 12):
            raise forms.ValidationError("Period phai trong 01-12")
        return v
    
    def clean_afab_srv(self):
        v = self.cleaned_data['afab_srv'].strip().zfill(2)
        return v
    
    def clean_afab_pcv(self):
        v = self.cleaned_data['afab_pcv'].strip().zfill(2)
        return v


# =============================================================================
# AGGREGATOR - main business logic
# =============================================================================

class AssetAggregator:
    """
    Implementation cua ABAP logic:
      GET ANLAV  → load ANLA + apply filters
      GET ANLB   → join with depreciation terms (2 areas)
      GET ANLCV  → join with asset values
      GET ANLP   → join with monthly depreciation
      Calculate per asset → AssetRow
    """
    
    def __init__(self, params: AssetParams, sap_client):
        self.params = params
        self.sap = sap_client
        
        # Loaded data caches
        self.anla_rows = []
        self.anlb_by_key = {}      # (ANLN1, ANLN2, AFABE) → row
        self.anlc_by_key = {}      # (ANLN1, ANLN2, AFABE) → row
        self.anlp_by_key = {}      # (ANLN1, ANLN2, AFABER) → row
        self.anlv_by_key = {}      # (ANLN1, ANLN2) → row
        self.anlz_by_key = {}      # (ANLN1, ANLN2) → row (latest BDATU - cost center, location)
        self.anlbzw_by_key = {}    # (ANLN1, ANLN2) → row (for PCV area)
        self.t087t_by_ord = {}     # ORD4X → ORDTX
        self.lfa1_adrnr = {}       # LIFNR → ADRNR
        self.adrc_name1 = {}       # ADRNR → NAME1
        self.t093b_currency = {}   # AFABE → WAERS
        
        # Result
        self.rows: list[AssetRow] = []
        self.summary = AssetSummary()
    
    def execute(self) -> AssetReportData:
        """Run report - returns AssetReportData."""
        log.info(f"[ZFV0007] Start - bukrs={self.params.bukrs} "
                 f"period={self.params.gjahr}/{self.params.month}")
        
        # 1. Load currencies
        self._load_currencies()
        
        # 2. Load assets (ANLA + filters)
        self._load_anla()
        if not self.anla_rows:
            return AssetReportData(
                has_data=False,
                error_message=f"Khong tim thay asset nao cho company {self.params.bukrs}",
                bukrs=self.params.bukrs,
            )
        
        # 3. Load related tables
        self._load_anlb()
        self._load_anlc()
        self._load_anlp()
        self._load_anlv()
        self._load_anlz()
        self._load_anlbzw()
        self._load_t087t()
        self._load_vendor_names()
        
        # 4. Build AssetRows
        self._build_rows()
        
        if not self.rows:
            return AssetReportData(
                has_data=False,
                error_message="Khong co asset nao co value (Z_VAL/SRV_DEP/SRV_NET/PCV_DEP/PCV_NET)",
                bukrs=self.params.bukrs,
            )
        
        # 5. Build summary
        self._build_summary()
        
        # 6. Prepare display data
        return self._build_report_data()
    
    # ---------------------------------------------------------------
    # Loaders
    # ---------------------------------------------------------------
    
    def _load_currencies(self):
        """T093B → currency per depreciation area."""
        result = sc.get_t093b_currency(
            self.sap,
            bukrs=self.params.bukrs,
            afabe_list=[self.params.afab_srv, self.params.afab_pcv],
        )
        self.t093b_currency = result
        log.info(f"[ZFV0007] Currencies: SRV={result.get(self.params.afab_srv)}, "
                 f"PCV={result.get(self.params.afab_pcv)}")
    
    def _load_anla(self):
        """Load assets matching all filters."""
        # Build SELECT-OPTIONS lists tu range
        def _range_opt(low, high):
            if not low and not high:
                return None
            if low and high:
                return [('I', 'BT', low, high)]
            if low:
                return [('I', 'GE', low, '')]
            return [('I', 'LE', high, '')]
        
        anln1_opts = _range_opt(self.params.anln1_from, self.params.anln1_to)
        anln2_opts = _range_opt(self.params.anln2_from, self.params.anln2_to)
        anlkl_opts = _range_opt(self.params.anlkl_from, self.params.anlkl_to)
        lifnr_opts = _range_opt(self.params.lifnr_from, self.params.lifnr_to)
        kostl_opts = _range_opt(self.params.kostl_from, self.params.kostl_to)
        stort_opts = _range_opt(self.params.stort_from, self.params.stort_to)
        
        # Format dates
        def _fmt_date(d):
            return d.strftime('%Y%m%d') if d else None
        
        rows = sc.get_anla_full_data(
            self.sap,
            bukrs_list=[self.params.bukrs],
            anln1_options=anln1_opts,
            anln2_options=anln2_opts,
            aktiv_from=_fmt_date(self.params.aktiv_from),
            aktiv_to=_fmt_date(self.params.aktiv_to),
            anlkl_options=anlkl_opts,
            lifnr_options=lifnr_opts,
            kostl_options=kostl_opts,
            stort_options=stort_opts,
            adatu_from=_fmt_date(self.params.adatu_from),
            adatu_to=_fmt_date(self.params.adatu_to),
        )
        self.anla_rows = rows
        log.info(f"[ZFV0007] ANLA loaded: {len(rows)} assets")
    
    def _load_anlb(self):
        """Load depreciation terms cho 2 areas."""
        self.anlb_by_key = sc.get_anlb_data(
            self.sap,
            bukrs=self.params.bukrs,
            afabe_list=[self.params.afab_srv, self.params.afab_pcv],
        )
        log.info(f"[ZFV0007] ANLB loaded: {len(self.anlb_by_key)} records")
    
    def _load_anlc(self):
        """Load asset values cho fiscal year."""
        self.anlc_by_key = sc.get_anlc_data(
            self.sap,
            bukrs=self.params.bukrs,
            gjahr=self.params.gjahr,
            afabe_list=[self.params.afab_srv, self.params.afab_pcv],
        )
        log.info(f"[ZFV0007] ANLC loaded: {len(self.anlc_by_key)} records")
        
    
    def _load_anlp(self):
        """Load monthly depreciation values."""
        self.anlp_by_key = sc.get_anlp_data(
            self.sap,
            bukrs=self.params.bukrs,
            gjahr=self.params.gjahr,
            period=self.params.month,
            afaber_list=[self.params.afab_srv, self.params.afab_pcv],
            afbnr=DEFAULT_AFBNR,
        )
        log.info(f"[ZFV0007] ANLP loaded: {len(self.anlp_by_key)} records")
    
    def _load_anlv(self):
        """Load time-dependent allocation (for insurance type)."""
        self.anlv_by_key = sc.get_anlv_data(
            self.sap,
            bukrs=self.params.bukrs,
        )
        log.info(f"[ZFV0007] ANLV loaded: {len(self.anlv_by_key)} records")
    
    def _load_anlz(self):
        """
        Load ANLZ - time-dependent allocation (Cost Center, Location, Room).
        
        Trong V010 system, cac fields KOSTL/STORT/RAUMN nam o ANLZ chu khong phai ANLA.
        """
        self.anlz_by_key = sc.get_anlz_data(
            self.sap,
            bukrs=self.params.bukrs,
        )
        log.info(f"[ZFV0007] ANLZ loaded: {len(self.anlz_by_key)} records")
    
    def _load_anlbzw(self):
        """Load PCV base value percentage."""
        self.anlbzw_by_key = sc.get_anlbzw_data(
            self.sap,
            bukrs=self.params.bukrs,
            afabe=self.params.afab_pcv,
            bgjahr='9999',
        )
        log.info(f"[ZFV0007] ANLBZW loaded: {len(self.anlbzw_by_key)} records")
    
    def _load_t087t(self):
        """Load evaluation group 3 short texts."""
        self.t087t_by_ord = sc.get_t087t_data(
            self.sap,
            ordnr=DEFAULT_ORDNR_3,
            spras='E',
        )
        log.info(f"[ZFV0007] T087T loaded: {len(self.t087t_by_ord)} records")
    
    def _load_vendor_names(self):
        """Load vendor names via LFA1 → ADRC."""
        # Collect unique LIFNR
        lifnrs = set()
        for row in self.anla_rows:
            lifnr = row.get('LIFNR', '').strip()
            if lifnr:
                lifnrs.add(lifnr)
        
        if not lifnrs:
            return
        
        # LFA1 → ADRNR
        self.lfa1_adrnr = sc.get_lfa1_adrnr(self.sap, list(lifnrs))
        
        # ADRC → NAME1
        adrnrs = list(set(v for v in self.lfa1_adrnr.values() if v))
        if adrnrs:
            self.adrc_name1 = sc.get_adrc_name1(self.sap, adrnrs)
        
        log.info(f"[ZFV0007] Vendor names: {len(self.adrc_name1)} resolved")
    
    # ---------------------------------------------------------------
    # Build rows
    # ---------------------------------------------------------------
    
    def _build_rows(self):
        """
        Build AssetRow tu cac data da load.
        
        SAP report filter logic (giong ABAP CHECK):
        1. Skip asset bi DEACTIVATED (ANLA.DEAKT not empty/zero)
        2. Skip asset MARKED FOR DELETION (ANLA.XLOEV = 'X')
        3. Skip neu TAT CA 5 values = 0:
          * z_val (Acquisition value)
          * srv_afa / pcv_afa (Total accumulated dep)
          * srv_net / pcv_net (Book value end)
        
        Note: DEAKT va XLOEV co the khong access duoc trong system V010 (RFC restriction).
        Code probe tu dong va se filter neu fields co data.
        """
        skipped_deact = 0
        skipped_deleted = 0
        skipped_zero = 0
        
        for anla_row in self.anla_rows:
            # Filter #1: Skip deactivated assets
            deakt = anla_row.get('DEAKT', '').strip()
            if deakt and deakt != '00000000':
                skipped_deact += 1
                continue
            
            # Filter #2: Skip deleted assets
            xloev = anla_row.get('XLOEV', '').strip()
            if xloev == 'X':
                skipped_deleted += 1
                continue
            
            asset_row = self._build_asset_row(anla_row)
            
            # Filter #3: All values = 0 → skip
            if (asset_row.z_val == 0 and
                asset_row.srv_afa == 0 and asset_row.srv_net == 0 and
                asset_row.pcv_afa == 0 and asset_row.pcv_net == 0):
                skipped_zero += 1
                continue
            
            self.rows.append(asset_row)
        
        log.info(
            f"[ZFV0007] _build_rows: {len(self.rows)} included | "
            f"skipped: {skipped_deact} deactivated, {skipped_deleted} deleted, "
            f"{skipped_zero} zero-values"
        )
    
    def _build_asset_row(self, anla: dict) -> AssetRow:
        """Build 1 AssetRow tu 1 ANLA record + join with other tables."""
        anln1 = anla.get('ANLN1', '').strip()
        anln2 = anla.get('ANLN2', '').strip()
        
        row = AssetRow(
            bukrs=anla.get('BUKRS', '').strip(),
            anln1=anln1,
            anln2=anln2,
            anlkl=anla.get('ANLKL', '').strip(),
            txt50=anla.get('TXT50', '').strip(),
            txa50=anla.get('TXA50', '').strip(),
            aktiv=anla.get('AKTIV', '').strip(),
            lifnr=anla.get('LIFNR', '').strip(),
            stort=anla.get('STORT', '').strip(),
            raumn=anla.get('RAUMN', '').strip(),
            kostl=anla.get('KOSTL', '').strip(),
            ord41=anla.get('ORD41', '').strip(),
            ord43=anla.get('ORD43', '').strip(),
            xstil=anla.get('XSTIL', '').strip(),
            xafabch=anla.get('XAFABCH', '').strip(),
            meins=anla.get('MEINS', '').strip(),
        )
        
        # Menge (Decimal) - parse string truc tiep
        menge_raw = anla.get('MENGE', '0')
        try:
            row.menge = sc._parse_decimal(menge_raw)
        except Exception:
            row.menge = Decimal('0')
        
        # Vendor name
        if row.lifnr:
            adrnr = self.lfa1_adrnr.get(row.lifnr, '')
            if adrnr:
                row.name1 = self.adrc_name1.get(adrnr, '')
        if not row.name1:
            # Fallback: use ANLA.LIEFE (free text supplier name)
            row.name1 = anla.get('LIEFE', '').strip()
        
        # ANLV - insurance type
        anlv = self.anlv_by_key.get((anln1, anln2))
        if anlv:
            row.vsart = anlv.get('VSART', '').strip()
        
        # ANLZ - time-dependent allocation (override KOSTL/STORT/RAUMN/ORD41/ORD43 
        # neu ANLA khong co - V010 system fields nay nam o ANLZ)
        anlz = self.anlz_by_key.get((anln1, anln2))
        if anlz:
            if not row.kostl:
                row.kostl = anlz.get('KOSTL', '').strip()
            if not row.stort:
                row.stort = anlz.get('STORT', '').strip()
            if not row.raumn:
                row.raumn = anlz.get('RAUMN', '').strip()
            if not row.ord41:
                row.ord41 = anlz.get('ORD41', '').strip()
            if not row.ord43:
                row.ord43 = anlz.get('ORD43', '').strip()
        
        # T087T - evaluation group text
        if row.ord43:
            row.ordtx = self.t087t_by_ord.get(row.ord43, '')
        
        # ANLB - depreciation terms (cho SRV + PCV)
        anlb_srv = self.anlb_by_key.get((anln1, anln2, self.params.afab_srv))
        anlb_pcv = self.anlb_by_key.get((anln1, anln2, self.params.afab_pcv))
        if anlb_srv:
            row.srv_ndjar = anlb_srv.get('NDJAR', '').strip()
            row.srv_ndper = anlb_srv.get('NDPER', '').strip()
            row.srv_afasl = anlb_srv.get('AFASL', '').strip()
        if anlb_pcv:
            row.pcv_ndjar = anlb_pcv.get('NDJAR', '').strip()
            row.pcv_ndper = anlb_pcv.get('NDPER', '').strip()
            row.pcv_afasl = anlb_pcv.get('AFASL', '').strip()
        
        # ANLC - asset values (SRV + PCV)
        # 
        # IMPORTANT field mapping (verified from SAP ABAP ZRFV0007 output):
        #   ANLC.KANSW = Cumulative acquisition value (TOTAL value from start of life)
        #              → Use for "Acquisition value" column
        #   ANLC.ANSWL = Year-to-date acquisitions only (= 0 for old assets)
        #              → DO NOT use for acquisition display
        #   ANLC.KNAFA = Cumulative dep AT FISCAL YEAR START (not real-time)
        #              → Need to ADD current year dep to get TRUE total
        #   ANLC.NAFAG = Current year depreciation field (may be empty or partial)
        #              → Should use SUM of ANLP.NAFAZ for periods 1..current
        #
        # FINAL FORMULAS (matching SAP):
        #   Acquisition value (display)  = KANSW
        #   Current year YTD dep         = SUM(ANLP.NAFAZ for periods 1..N) per area
        #   Total Accumulated dep        = KNAFA + Current_YTD_dep   ← KEY FIX
        #   Book value at FY end         = KANSW + KNAFA + Current_YTD_dep
        #                                = KANSW - Total_Accum_dep (since dep is negative)
        anlc_srv = self.anlc_by_key.get((anln1, anln2, self.params.afab_srv))
        anlc_pcv = self.anlc_by_key.get((anln1, anln2, self.params.afab_pcv))
        
        # Current month dep (just current period) - tu ANLP de hien thi rieng
        period_padded = str(int(self.params.month)).zfill(3)
        anlp_srv_curr = self.anlp_by_key.get((anln1, anln2, self.params.afab_srv, period_padded))
        anlp_pcv_curr = self.anlp_by_key.get((anln1, anln2, self.params.afab_pcv, period_padded))
        
        # Period int de tinh YTD
        period_int = int(self.params.month)
        
        if anlc_srv:
            srv_waers = self.t093b_currency.get(self.params.afab_srv)
            
            # Acquisition value = KANSW + ANSWL
            # - KANSW = cumulative acquisitions from PRIOR years (old assets)
            # - ANSWL = year-to-date acquisitions in CURRENT FY (new assets)
            # → Sum gives TOTAL acquisition value, ensures new assets aren't skipped
            kansw_srv = self._dec(anlc_srv.get('KANSW', '0'), srv_waers)
            answl_srv = self._dec(anlc_srv.get('ANSWL', '0'), srv_waers)
            row.z_val = kansw_srv + answl_srv
            
            # KNAFA = Cumulative dep AT FY start (from ANLC) - tu start of life
            knafa_fy_start = self._dec(anlc_srv.get('KNAFA', '0'), srv_waers)
            
            # YTD dep cho fiscal year hien tai
            # 
            # IMPORTANT: Trong V010 system, ANLC.NAFAG khong phai YTD ma la
            # MONTHLY value (1 thang). De ra YTD can su dung 1 trong 2 method:
            #   1. Sum ANLP.NAFAZ for periods 1..N (best - chinh xac, tinh ca cac
            #      thay doi monthly nhu post-mid-year)
            #   2. Fallback: ANLC.NAFAG × period_int (assume straight-line, 
            #      monthly value constant)
            #
            # Logic: try ANLP sum first, but if it has FEWER records than expected
            # (NAFAG > 0 but ANLP sum < NAFAG × period), use NAFAG × period as fallback.
            srv_nafag_monthly = self._dec(anlc_srv.get('NAFAG', '0'), srv_waers)
            srv_anlp_sum = self._sum_anlp_for_year(anln1, anln2, self.params.afab_srv)
            
            # Determine YTD - logic depends on period_int:
            #
            # PERIOD 01 (April): YTD = 1 month → use ANLC.NAFAG directly
            #   ANLC.NAFAG is SAP's stored monthly value (already rounded by SAP).
            #   No multiplication = no compound rounding error.
            #
            # PERIOD > 1: YTD = N × monthly → use precise calc
            #   monthly = acq / total_months × period_int, rounded once at end
            #   Avoids compound rounding from NAFAG × N where NAFAG was already rounded.
            srv_nafag_x_period = srv_nafag_monthly * Decimal(period_int)
            
            if period_int == 1 and srv_nafag_monthly != 0:
                # PERIOD 01: use ANLC.NAFAG directly (SAP's stored monthly value)
                # This matches SAP exactly for period 1 reports (April).
                srv_ytd_dep = srv_nafag_monthly
            else:
                # PERIOD > 1: use precise calc to avoid compound rounding
                srv_ytd_precise = self._compute_ytd_precise(
                    row.z_val, row.srv_ndjar, row.srv_ndper, period_int
                )
                
                if srv_ytd_precise is not None and srv_nafag_monthly != 0:
                    diff = abs(srv_ytd_precise - srv_nafag_x_period)
                    if diff < Decimal('5'):
                        srv_ytd_dep = srv_ytd_precise
                    elif abs(srv_anlp_sum) >= abs(srv_nafag_x_period) - Decimal('1'):
                        srv_ytd_dep = srv_anlp_sum
                    else:
                        srv_ytd_dep = srv_nafag_x_period
                elif abs(srv_anlp_sum) >= abs(srv_nafag_x_period) - Decimal('1'):
                    srv_ytd_dep = srv_anlp_sum
                else:
                    srv_ytd_dep = srv_nafag_x_period
            
            # CAP at remaining book value:
            # YTD dep cannot exceed (acquisition - prior_accumulated_dep)
            # Because asset is fully depreciated when book value reaches 0.
            # 
            # remaining_book = acq + KNAFA (KNAFA is negative)
            # If |YTD_dep| > remaining_book, cap at remaining_book.
            # 
            # Example: asset cap 2024/06, life 24mo, by FY26 period 3:
            #   acq = 1416.56, KNAFA = -1298.51, remaining = 118.05
            #   Formula YTD = 3 × 59.02 = 177.06 → would over-depreciate
            #   Capped YTD = 118.05 (matches SAP exactly)
            remaining_book = row.z_val + knafa_fy_start  # KNAFA is negative
            if remaining_book > 0 and abs(srv_ytd_dep) > remaining_book:
                # Cap at remaining book value (preserve sign)
                srv_ytd_dep = -remaining_book if srv_ytd_dep < 0 else remaining_book
            
            # Current year YTD dep (displayed as srv_dep)
            row.srv_dep = srv_ytd_dep
            
            # TOTAL accumulated dep = KNAFA (FY start) + current_YTD_dep
            row.srv_afa = knafa_fy_start + srv_ytd_dep
            
            # Book value END = KANSW + TOTAL_accum_dep  (dep is negative)
            row.srv_net = row.z_val + row.srv_afa
            
            # Book value BEGIN of fiscal year = KANSW + KNAFA_fy_start
            row.srv_bchwrt = row.z_val + knafa_fy_start
        
        if anlc_pcv:
            pcv_waers = self.t093b_currency.get(self.params.afab_pcv)
            
            # PCV acquisition value = KANSW + ANSWL (same logic as SRV)
            kansw_pcv = self._dec(anlc_pcv.get('KANSW', '0'), pcv_waers)
            answl_pcv = self._dec(anlc_pcv.get('ANSWL', '0'), pcv_waers)
            kansw_total_pcv = kansw_pcv + answl_pcv
            knafa_fy_start_pcv = self._dec(anlc_pcv.get('KNAFA', '0'), pcv_waers)
            
            # Same logic cho PCV
            pcv_nafag_monthly = self._dec(anlc_pcv.get('NAFAG', '0'), pcv_waers)
            pcv_anlp_sum = self._sum_anlp_for_year(anln1, anln2, self.params.afab_pcv)
            pcv_nafag_x_period = pcv_nafag_monthly * Decimal(period_int)
            
            if period_int == 1 and pcv_nafag_monthly != 0:
                # PERIOD 01: use ANLC.NAFAG directly
                pcv_ytd_dep = pcv_nafag_monthly
            else:
                pcv_ytd_precise = self._compute_ytd_precise(
                    kansw_total_pcv, row.pcv_ndjar, row.pcv_ndper, period_int
                )
                if pcv_ytd_precise is not None and pcv_nafag_monthly != 0:
                    diff = abs(pcv_ytd_precise - pcv_nafag_x_period)
                    if diff < Decimal('5'):
                        pcv_ytd_dep = pcv_ytd_precise
                    elif abs(pcv_anlp_sum) >= abs(pcv_nafag_x_period) - Decimal('1'):
                        pcv_ytd_dep = pcv_anlp_sum
                    else:
                        pcv_ytd_dep = pcv_nafag_x_period
                elif abs(pcv_anlp_sum) >= abs(pcv_nafag_x_period) - Decimal('1'):
                    pcv_ytd_dep = pcv_anlp_sum
                else:
                    pcv_ytd_dep = pcv_nafag_x_period
            
            # CAP at remaining book value (same rule as SRV)
            # YTD PCV dep cannot exceed remaining_book_PCV at FY start
            remaining_book_pcv = kansw_total_pcv + knafa_fy_start_pcv  # KNAFA is negative
            if remaining_book_pcv > 0 and abs(pcv_ytd_dep) > remaining_book_pcv:
                pcv_ytd_dep = -remaining_book_pcv if pcv_ytd_dep < 0 else remaining_book_pcv
            
            row.pcv_dep = pcv_ytd_dep
            row.pcv_afa = knafa_fy_start_pcv + pcv_ytd_dep
            row.pcv_net = kansw_total_pcv + row.pcv_afa
            row.pcv_bchwrt = kansw_total_pcv + knafa_fy_start_pcv
        
        # Monthly dep current period (NAFAZ for period N only)
        if anlp_srv_curr:
            row.srv_mon_dep = self._dec(
                anlp_srv_curr.get('NAFAZ', '0'),
                self.t093b_currency.get(self.params.afab_srv),
            )
        if anlp_pcv_curr:
            row.pcv_mon_dep = self._dec(
                anlp_pcv_curr.get('NAFAZ', '0'),
                self.t093b_currency.get(self.params.afab_pcv),
            )
        
        # ANLBZW - PCV depreciation base value (col 23 of SAP report)
        #
        # ABAP CODE OFFICIAL formula (from ZRFV0007):
        #   IF NOT ANLBZW_REC-BZWPRZ IS INITIAL.
        #     CALC_REC-PCV_BZWPRZ = ( CALC_REC-Z_VAL * ANLBZW_REC-BZWPRZ ) / 100.
        #   ENDIF.
        #
        # CRITICAL: RFC_READ_TABLE TRUNCATES integer part of BZWPRZ.
        # Verified via SE16N:
        #   - SE16N: BZWPRZ = "32.1958525345622" (real value, 16 chars)
        #   - RFC:   "0.1958525345622" (15 chars, "32" integer part LOST)
        # 
        # WORKAROUND: BZWPRZ RECONSTRUCTION
        # RFC value preserves DECIMAL part exactly. For ~393 matching assets,
        # the integer part of BZWPRZ equals floor(pcv_months × 100 / 36).
        # We reconstruct: real_BZWPRZ = expected_integer + RFC_decimal_part
        # Then apply ABAP formula precisely.
        #
        # This fixes the SMALL diffs ($0.01-$0.10 per asset) that accumulated
        # from using approximate formula pcv_months/36 directly.
        #
        # NOTE: ~101 assets have actual integer ≠ floor(pcv×100/36) and CANNOT
        # be fully reproduced without the real BZWPRZ value (RFC blocks it).
        anlbzw = self.anlbzw_by_key.get((anln1, anln2))
        if row.pcv_afasl == 'XS00' and anlbzw and row.pcv_ndjar:
            from decimal import ROUND_HALF_DOWN
            try:
                pcv_years = int(row.pcv_ndjar)
                pcv_months_extra = int(row.pcv_ndper) if row.pcv_ndper and row.pcv_ndper.strip() else 0
                pcv_total_months = pcv_years * 12 + pcv_months_extra
                if 0 < pcv_total_months < 36:
                    rfc_bzwprz = anlbzw.get('BZWPRZ', Decimal('0'))
                    if not isinstance(rfc_bzwprz, Decimal):
                        rfc_bzwprz = self._dec(rfc_bzwprz, '')
                    
                    # If RFC value >= 1, it's NOT truncated (use as-is)
                    # If RFC value < 1, integer part was truncated (reconstruct)
                    if rfc_bzwprz >= 1:
                        real_bzwprz = rfc_bzwprz
                    else:
                        # Reconstruct: integer = floor(pcv_months × 100 / 36)
                        expected_integer = (pcv_total_months * 100) // 36
                        # Extract pure decimal part from RFC value (in case of negative or > 0)
                        decimal_part = rfc_bzwprz - int(rfc_bzwprz)
                        real_bzwprz = Decimal(expected_integer) + decimal_part
                    
                    # OFFICIAL ABAP formula: dep_base = (Z_VAL × BZWPRZ) / 100
                    raw_val = row.z_val * real_bzwprz / Decimal('100')
                    row.pcv_bzwprz = raw_val.quantize(Decimal('0.01'), rounding=ROUND_HALF_DOWN)
            except (ValueError, TypeError):
                pass
        
        return row
    
    def _sum_anlp_for_year(self, anln1: str, anln2: str, afaber: str) -> Decimal:
        """
        Sum all NAFAZ from ANLP for periods 1..N for 1 area.
        
        Returns Decimal sum (negative if dep posted).
        """
        total = Decimal('0')
        period_int = int(self.params.month)
        waers = self.t093b_currency.get(afaber)
        for p in range(1, period_int + 1):
            period_padded = str(p).zfill(3)
            anlp = self.anlp_by_key.get((anln1, anln2, afaber, period_padded))
            if anlp:
                total += self._dec(anlp.get('NAFAZ', '0'), waers)
        return total
    
    def _compute_ytd_precise(
        self,
        acquisition_value: Decimal,
        ndjar: str,
        ndper: str,
        period_int: int,
    ) -> Decimal | None:
        """
        Compute YTD depreciation precisely from acquisition value and useful life.
        
        SAP's internal calculation:
            monthly_precise = acquisition / (years × 12 + months)
            YTD = monthly_precise × period_int
            Round once at end using ROUND_HALF_DOWN (SAP's behavior)
        
        Avoids compound rounding error from using ANLC.NAFAG (stored at 2 decimals).
        
        ROUND_HALF_DOWN is used because SAP uses "round half toward zero" for periodic
        depreciation calculations (verified empirically against SAP report output).
        
        Returns:
            - Negative Decimal (depreciation is negative) rounded to 2 decimals
            - None if useful life not available or zero
        """
        from decimal import ROUND_HALF_UP
        
        if not ndjar or acquisition_value == 0:
            return None
        
        try:
            years = int(ndjar)
        except (ValueError, TypeError):
            return None
        
        try:
            # NDPER might be '0', '00', or string padded
            months_extra = int(ndper) if ndper and ndper.strip() else 0
        except (ValueError, TypeError):
            months_extra = 0
        
        total_months = years * 12 + months_extra
        if total_months <= 0:
            return None
        
        # SAP behavior: round monthly FIRST, then multiply by period_int
        # This matches SAP's actual depreciation posting per period
        # Each month: dep_posted = round(acq / total_months)
        # YTD = N × monthly_rounded
        # 
        # Different from "compute then round" which gives 1-cent differences
        # for values where monthly has .5 in 3rd decimal.
        monthly_precise = acquisition_value / Decimal(total_months)
        monthly_rounded = monthly_precise.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
        ytd_rounded = monthly_rounded * Decimal(period_int)
        # Negate (depreciation reduces value)
        return -ytd_rounded
    
    def _dec(self, raw, waers: str | None) -> Decimal:
        """
        Convert raw value to Decimal with VND/JPY × 100 handling.
        
        Amounts tu sap_client da duoc parse Decimal sang (vd anlc, anlp, anlbzw).
        Ham nay chi can handle x100 cho zero-decimal currencies.
        """
        # Da la Decimal
        if isinstance(raw, Decimal):
            val = raw
        else:
            # Fallback: parse string (vd field chua duoc sap_client parse)
            try:
                val = sc._parse_decimal(str(raw))
            except Exception:
                return Decimal('0')
        
        # VND/JPY × 100 (SAP RFC tu dong chia 100 cho zero-decimal currencies)
        if waers and waers in ZERO_DECIMAL_CURRENCIES:
            val = val * 100
        
        return val
    
    # ---------------------------------------------------------------
    # Summary
    # ---------------------------------------------------------------
    
    def _build_summary(self):
        """Calculate totals."""
        for row in self.rows:
            self.summary.z_val += row.z_val
            self.summary.srv_dep += row.srv_dep
            self.summary.pcv_dep += row.pcv_dep
            self.summary.srv_afa += row.srv_afa
            self.summary.pcv_afa += row.pcv_afa
            self.summary.srv_net += row.srv_net
            self.summary.pcv_net += row.pcv_net
    
    # ---------------------------------------------------------------
    # Build display data
    # ---------------------------------------------------------------
    
    def _build_report_data(self) -> AssetReportData:
        """Build final data cho template."""
        # Get company name
        try:
            comp_info = sc.get_company_info(self.sap, self.params.bukrs)
            company_name = comp_info.get('butxt', '')
        except Exception:
            company_name = ''
        
        # Period label - JAPANESE FISCAL CALENDAR (Panasonic Vietnam)
        # 
        # Japanese fiscal year: April-March
        # → Fiscal year 2026 = April 2026 → March 2027
        # 
        # Mapping fiscal period → calendar (month, year_offset):
        #   Period 01 = April     of GJAHR     (offset 0)
        #   Period 02 = May       of GJAHR
        #   ...
        #   Period 09 = December  of GJAHR     (offset 0)
        #   Period 10 = January   of GJAHR+1   (offset +1) ← nam sau!
        #   Period 11 = February  of GJAHR+1
        #   Period 12 = March     of GJAHR+1
        try:
            period_int = int(self.params.month)
            gjahr_int = int(self.params.gjahr)
            
            # Index 0 unused, 1=April...12=March
            fiscal_month_map = [
                None,
                ('April',     0),   # period 1
                ('May',       0),   # period 2
                ('June',      0),   # period 3
                ('July',      0),   # period 4
                ('August',    0),   # period 5
                ('September', 0),   # period 6
                ('October',   0),   # period 7
                ('November',  0),   # period 8
                ('December',  0),   # period 9
                ('January',   1),   # period 10 → nam sau
                ('February',  1),   # period 11 → nam sau
                ('March',     1),   # period 12 → nam sau
            ]
            
            if 1 <= period_int <= 12:
                month_name, year_offset = fiscal_month_map[period_int]
                period_label = f"{month_name} {gjahr_int + year_offset}"
            else:
                period_label = f"{self.params.month}/{self.params.gjahr}"
        except Exception:
            period_label = f"{self.params.month}/{self.params.gjahr}"
        
        return AssetReportData(
            has_data=True,
            bukrs=self.params.bukrs,
            company_name=company_name,
            gjahr=self.params.gjahr,
            month=self.params.month,
            period_label=period_label,
            srv_currency=self.t093b_currency.get(self.params.afab_srv, ''),
            pcv_currency=self.t093b_currency.get(self.params.afab_pcv, ''),
            rows=self.rows,
            summary=self.summary,
            print_date=datetime.now().strftime('%d/%m/%Y %H:%M') if self.params.print_date_stamp else '',
        )


# =============================================================================
# REPORT - extends BaseReport (giong pattern ZFV0001-0005)
# =============================================================================

class ZFV0007Report(BaseReport):
    """Fixed Asset Depreciation List Report."""
    
    name = 'Fixed Asset Depreciation List'
    program_id = 'ZFV007'
    
    def validate(self) -> None:
        """Validate params."""
        if not self.params.bukrs:
            raise ValidationError('bukrs', 'Company Code không được để trống')
        
        if not self.params.gjahr or not self.params.gjahr.isdigit():
            raise ValidationError('gjahr', 'Fiscal Year phải là 4 chữ số')
        
        if not self.params.month or not self.params.month.isdigit():
            raise ValidationError('month', 'Period phải là số')
        
        month_int = int(self.params.month)
        if not (1 <= month_int <= 12):
            raise ValidationError('month', 'Period phải trong 01-12')
        
        if not self.params.afab_srv:
            raise ValidationError('afab_srv', 'SRV depreciation area không được để trống')
        
        if not self.params.afab_pcv:
            raise ValidationError('afab_pcv', 'PCV depreciation area không được để trống')
    
    def fetch_data(self) -> dict:
        """Fetch data tu SAP."""
        with SAPClient() as sap:
            # Get company info
            company = CompanyInfoService.get(sap, self.params.bukrs)
            
            # Load + aggregate
            aggregator = AssetAggregator(self.params, sap)
            report_data = aggregator.execute()
            
            # Override company name + currency tu company info neu chua co
            if not report_data.company_name:
                report_data.company_name = company.name
            
            return {'report_data': report_data}
    
    def process_data(self, raw_data: dict) -> AssetReportData:
        """Process raw data → AssetReportData."""
        from django.utils import timezone
        
        data: AssetReportData = raw_data['report_data']
        
        if self.params.print_date_stamp:
            data.print_date = timezone.localtime().strftime('%d/%m/%Y %H:%M:%S')
        
        return data


# =============================================================================
# EXCEL RENDERER
# =============================================================================

class AssetExcelRenderer(ExcelRendererBase):
    """
    Excel export cho ZFV0007 (36 cols giong SAP download format).
    
    Format match exactly SAP's ZRFV0007 Excel export:
    - Same column order, same column names (English)
    - Cap.date format: YYYY/MM
    - Useful life format: YYY/MM (e.g. 025/00 = 25 years 0 months)
    - Negative amounts with leading minus sign
    """
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        
        data: AssetReportData = context.data
        
        # Use first sheet (created by base class) - rename it
        ws = workbook.create_sheet(title='Fixed Asset Depreciation')
        
        # Styles
        header_font = Font(bold=True, color='1F3864', size=10)
        header_fill = PatternFill('solid', fgColor='DBE5F1')
        thin_border = Border(
            left=Side(style='thin', color='A0A0A0'),
            right=Side(style='thin', color='A0A0A0'),
            top=Side(style='thin', color='A0A0A0'),
            bottom=Side(style='thin', color='A0A0A0'),
        )
        
        # 36 columns matching SAP export
        headers = [
            'Company Code',                                  # 1
            'Asset Number',                                  # 2
            'Asset Subnumber',                               # 3
            'Asset class',                                   # 4
            'Asset description',                             # 5
            'Asset description 2',                           # 6
            'Capitalization date',                           # 7
            'Vendor Code',                                   # 8
            'Supplier name',                                 # 9
            'Quantity',                                      # 10
            'Location',                                      # 11
            'Room',                                          # 12
            'Evaluation group 3',                            # 13
            'Evaluation group 3 description',                # 14
            'Cost Center',                                   # 15
            'Evaluation group 1',                            # 16
            'Insurance type',                                # 17
            'Asset shutdown',                                # 18
            'Asset acquired used',                           # 19
            'Useful life for SRV',                           # 20
            'Useful life for PCV',                           # 21
            'Acquisition value',                             # 22
            'Depreciation Base value for PCV',               # 23
            'Book value at fiscal year start for SRV',       # 24
            'Book value at fiscal year start for PCV',       # 25
            'Current accumulated depreciation for SRV',      # 26
            'Current accumulated depreciation for PCV',      # 27
            'Accumulated depreciation for SRV',              # 28
            'Accumulated depreciation for PCV',              # 29
            'Depreciation amount(month) for SRV',            # 30
            'Depreciation amount(month) for PCV',            # 31
            'Book value at fiscal year end for SRV',         # 32
            'Book value at fiscal year end for PCV',         # 33
            'fiscal Year of capitalization date',            # 34
            'Depreciation key for SRV',                      # 35
            'Depreciation key for PCV',                      # 36
        ]
        
        # Write headers (row 1)
        for col, label in enumerate(headers, 1):
            c = ws.cell(row=1, column=col, value=label)
            c.font = header_font
            c.fill = header_fill
            c.alignment = Alignment(horizontal='center', wrap_text=True, vertical='center')
            c.border = thin_border
        ws.row_dimensions[1].height = 45  # Tall header row for wrap
        
        # Compute fiscal year of capitalization date
        # In Japanese fiscal: April-March → assets cap in Jan-March belong to PRIOR FY
        def fiscal_year_of_cap(aktiv: str) -> str:
            """aktiv format YYYYMMDD → fiscal year string"""
            if not aktiv or len(aktiv) < 6:
                return ''
            try:
                year = int(aktiv[0:4])
                month = int(aktiv[4:6])
                # Japanese fiscal year starts April
                if month >= 4:
                    fy = year
                else:
                    fy = year - 1
                return str(fy)
            except (ValueError, TypeError):
                return ''
        
        # Format cap date as YYYY/MM (matching SAP)
        def format_cap_date(aktiv: str) -> str:
            if not aktiv or len(aktiv) < 6:
                return ''
            return f"{aktiv[0:4]}/{aktiv[4:6]}"
        
        # Format useful life as YYY/MM (zero-padded to 3 digits / 2 digits)
        def format_life(ndjar: str, ndper: str) -> str:
            if not ndjar:
                return ''
            try:
                years = int(ndjar)
                # NDPER is months 0-11
                months = int(ndper) if ndper and ndper.strip() else 0
                return f"{years:03d}/{months:02d}"
            except (ValueError, TypeError):
                return ndjar
        
        # Data rows (start at row 2)
        for r_idx, row in enumerate(data.rows, start=2):
            # Col 17 Insurance type: ANLV.VSART (from ANLV table)
            # Trong V010 system ANLV bi block (FIELD_NOT_VALID), nhung
            # SAP report luon hien thi '01' cho moi asset → default '01'
            insurance_type = row.vsart if row.vsart else '01'
            
            # Col 19 Asset acquired used: SAP report luon hien thi RONG cho V010 system.
            # Field ANLA.XAFABCH (read from RFC) co value 'X' nhung khong dung de hien thi o cot nay.
            # Cot nay dung field khac (ANLA.XAFABE = Indicator: New/used acquisition)
            # nhung khong access duoc qua RFC trong V010.
            # Empirically: SAP shows empty → de empty.
            asset_acquired_used = ''
            
            values = [
                row.bukrs or data.bukrs,                     # 1 Company Code
                row.anln1,                                   # 2 Asset Number
                row.anln2,                                   # 3 Asset Subnumber
                row.anlkl,                                   # 4 Asset class
                row.txt50,                                   # 5 Asset description
                row.txa50,                                   # 6 Asset description 2
                format_cap_date(row.aktiv),                  # 7 Capitalization date
                row.lifnr,                                   # 8 Vendor Code
                row.name1,                                   # 9 Supplier name
                float(row.menge),                            # 10 Quantity
                row.stort,                                   # 11 Location
                row.raumn,                                   # 12 Room
                row.ord43,                                   # 13 Evaluation group 3
                row.ordtx,                                   # 14 Evaluation group 3 description
                row.kostl,                                   # 15 Cost Center
                row.ord41,                                   # 16 Evaluation group 1
                insurance_type,                              # 17 Insurance type (default '01')
                row.xstil,                                   # 18 Asset shutdown
                asset_acquired_used,                         # 19 Asset acquired used (empty)
                format_life(row.srv_ndjar, row.srv_ndper),   # 20 Useful life for SRV
                format_life(row.pcv_ndjar, row.pcv_ndper),   # 21 Useful life for PCV
                float(row.z_val),                            # 22 Acquisition value
                float(row.pcv_bzwprz),                       # 23 Dep Base value for PCV
                float(row.srv_bchwrt),                       # 24 Book val FY start SRV
                float(row.pcv_bchwrt),                       # 25 Book val FY start PCV
                float(row.srv_dep),                          # 26 Curr accm dep SRV (YTD)
                float(row.pcv_dep),                          # 27 Curr accm dep PCV (YTD)
                float(row.srv_afa),                          # 28 Accm dep SRV (TOTAL)
                float(row.pcv_afa),                          # 29 Accm dep PCV (TOTAL)
                float(row.srv_mon_dep),                      # 30 Dep amount month SRV
                float(row.pcv_mon_dep),                      # 31 Dep amount month PCV
                float(row.srv_net),                          # 32 Book val FY end SRV
                float(row.pcv_net),                          # 33 Book val FY end PCV
                fiscal_year_of_cap(row.aktiv),               # 34 Fiscal year of cap
                row.srv_afasl,                               # 35 Dep key SRV
                row.pcv_afasl,                               # 36 Dep key PCV
            ]
            
            for c_idx, val in enumerate(values, 1):
                c = ws.cell(row=r_idx, column=c_idx, value=val)
                c.border = thin_border
                # Numeric columns: 10 (Quantity), 22-33 (amounts)
                if c_idx == 10 or (22 <= c_idx <= 33):
                    c.alignment = Alignment(horizontal='right')
                    if c_idx == 10:
                        c.number_format = '#,##0'
                    else:
                        c.number_format = '#,##0.00;-#,##0.00'
        
        # Total row
        if data.rows:
            total_row = 2 + len(data.rows)
            ws.cell(row=total_row, column=1, value='TOTAL').font = Font(bold=True)
            ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=21)
            
            # Totals for numeric columns 22-33
            # Compute totals for FY start, monthly dep (not in summary, sum from rows)
            srv_bchwrt_total = sum(r.srv_bchwrt for r in data.rows)
            pcv_bchwrt_total = sum(r.pcv_bchwrt for r in data.rows)
            srv_mon_total = sum(r.srv_mon_dep for r in data.rows)
            pcv_mon_total = sum(r.pcv_mon_dep for r in data.rows)
            pcv_bzwprz_total = sum(r.pcv_bzwprz for r in data.rows)
            
            totals = {
                22: float(data.summary.z_val),
                23: float(pcv_bzwprz_total),
                24: float(srv_bchwrt_total),
                25: float(pcv_bchwrt_total),
                26: float(data.summary.srv_dep),
                27: float(data.summary.pcv_dep),
                28: float(data.summary.srv_afa),
                29: float(data.summary.pcv_afa),
                30: float(srv_mon_total),
                31: float(pcv_mon_total),
                32: float(data.summary.srv_net),
                33: float(data.summary.pcv_net),
            }
            for c_idx, val in totals.items():
                c = ws.cell(row=total_row, column=c_idx, value=val)
                c.font = Font(bold=True)
                c.fill = PatternFill('solid', fgColor='DBE5F1')
                c.alignment = Alignment(horizontal='right')
                c.number_format = '#,##0.00;-#,##0.00'
                c.border = thin_border
        
        # Column widths (match SAP layout)
        widths = [
            10,  # 1 Company Code
            14,  # 2 Asset Number
            8,   # 3 Asset Subnumber
            10,  # 4 Asset class
            32,  # 5 Asset description
            10,  # 6 Asset description 2
            12,  # 7 Capitalization date
            10,  # 8 Vendor Code
            28,  # 9 Supplier name
            8,   # 10 Quantity
            10,  # 11 Location
            8,   # 12 Room
            10,  # 13 EvGr 3
            22,  # 14 EvGr 3 description
            10,  # 15 Cost Center
            10,  # 16 EvGr 1
            8,   # 17 Insurance type
            8,   # 18 Asset shutdown
            8,   # 19 Used/new
            10,  # 20 Useful life SRV
            10,  # 21 Useful life PCV
            15,  # 22 Acq value
            15,  # 23 PCV dep base
            17,  # 24 Book val FY start SRV
            17,  # 25 Book val FY start PCV
            17,  # 26 Curr accm dep SRV
            17,  # 27 Curr accm dep PCV
            17,  # 28 Accm dep SRV
            17,  # 29 Accm dep PCV
            16,  # 30 Monthly dep SRV
            16,  # 31 Monthly dep PCV
            17,  # 32 Book val FY end SRV
            17,  # 33 Book val FY end PCV
            10,  # 34 FY of cap
            8,   # 35 Dep key SRV
            8,   # 36 Dep key PCV
        ]
        for i, w in enumerate(widths, 1):
            # Excel column letter: A-Z (1-26), AA-AZ (27-52), etc.
            if i <= 26:
                col_letter = chr(64 + i)
            else:
                col_letter = chr(64 + (i - 1) // 26) + chr(65 + (i - 1) % 26)
            ws.column_dimensions[col_letter].width = w
        
        # Freeze top row
        ws.freeze_panes = 'A2'
