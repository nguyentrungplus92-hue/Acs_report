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
    SAPClient,
    AssetMasterService, AssetTransactionService, EvalGroupTextService,
    parse_decimal,
)
from reports.sap_client import query_anep, query_anlp


log = logging.getLogger(__name__)


# =============================================================================
# CONSTANTS
# =============================================================================

DEFAULT_AFAB_SRV = '01'
DEFAULT_AFAB_PCV = '30'
DEFAULT_AFBNR = '01'
DEFAULT_ORDNR_3 = '3'

ZERO_DECIMAL_CURRENCIES = {'VND', 'JPY'}


# =============================================================================
# DATACLASSES
# =============================================================================

@dataclass
class AssetParams:
    bukrs: str
    gjahr: str
    month: str
    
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
    
    afab_srv: str = DEFAULT_AFAB_SRV
    afab_pcv: str = DEFAULT_AFAB_PCV
    
    print_date_stamp: bool = False


@dataclass
class AssetRow:
    bukrs: str = ''
    anln1: str = ''
    anln2: str = ''
    anlkl: str = ''
    txt50: str = ''
    txa50: str = ''
    aktiv: str = ''
    
    lifnr: str = ''
    name1: str = ''
    
    menge: Decimal = Decimal('0')
    meins: str = ''
    stort: str = ''
    raumn: str = ''
    kostl: str = ''
    ord41: str = ''
    ord43: str = ''
    ordtx: str = ''
    vsart: str = ''
    xstil: str = ''
    xafabch: str = ''
    
    srv_ndjar: str = ''
    srv_ndper: str = ''
    pcv_ndjar: str = ''
    pcv_ndper: str = ''
    
    srv_afasl: str = ''
    pcv_afasl: str = ''
    
    z_val: Decimal = Decimal('0')
    srv_bchwrt: Decimal = Decimal('0')
    pcv_bchwrt: Decimal = Decimal('0')
    srv_afa: Decimal = Decimal('0')
    pcv_afa: Decimal = Decimal('0')
    srv_dep: Decimal = Decimal('0')
    pcv_dep: Decimal = Decimal('0')
    srv_mon_dep: Decimal = Decimal('0')
    pcv_mon_dep: Decimal = Decimal('0')
    srv_net: Decimal = Decimal('0')
    pcv_net: Decimal = Decimal('0')
    
    pcv_bzwprz: Decimal = Decimal('0')


@dataclass
class AssetSummary:
    z_val: Decimal = Decimal('0')
    srv_dep: Decimal = Decimal('0')
    pcv_dep: Decimal = Decimal('0')
    srv_afa: Decimal = Decimal('0')
    pcv_afa: Decimal = Decimal('0')
    srv_net: Decimal = Decimal('0')
    pcv_net: Decimal = Decimal('0')


@dataclass
class AssetReportData:
    has_data: bool = True
    error_message: str = ''
    bukrs: str = ''
    company_name: str = ''
    gjahr: str = ''
    month: str = ''
    period_label: str = ''
    srv_currency: str = ''
    pcv_currency: str = ''
    rows: list = field(default_factory=list)
    summary: AssetSummary = field(default_factory=AssetSummary)
    print_date: str = ''
    
    rows_per_page: int = 30
    
    @property
    def pages(self) -> list[dict]:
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
    
    bukrs = forms.CharField(
        label='Company Code', max_length=4, required=True, initial='V010',
        widget=forms.TextInput(attrs={'placeholder': 'V010'}),
    )
    gjahr = forms.CharField(
        label='Fiscal Year', max_length=4, required=True,
        widget=forms.TextInput(attrs={'placeholder': 'Fiscal Year'}),
    )
    month = forms.CharField(
        label='Period (Month)', max_length=2, required=True,
        widget=forms.TextInput(attrs={'placeholder': 'Fiscal Period'}),
    )
    
    @staticmethod
    def _current_fiscal_period():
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
        
        fiscal_year, fiscal_period = self._current_fiscal_period()
        
        self.fields['gjahr'].initial = fiscal_year
        self.fields['month'].initial = fiscal_period
        
        if not self.is_bound:
            self.initial['bukrs'] = self.initial.get('bukrs') or 'V010'
            self.initial['gjahr'] = fiscal_year
            self.initial['month'] = fiscal_period
            
            self.fields['bukrs'].widget.attrs['value'] = self.initial['bukrs']
            self.fields['gjahr'].widget.attrs['value'] = fiscal_year
            self.fields['month'].widget.attrs['value'] = fiscal_period
    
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
    
    afab_srv = forms.CharField(
        label='Depreciation area (SRV legal)', max_length=2, required=True,
        initial=DEFAULT_AFAB_SRV,
    )
    afab_pcv = forms.CharField(
        label='Depreciation area (PCV)', max_length=2, required=True,
        initial=DEFAULT_AFAB_PCV,
    )
    
    print_date_stamp = forms.BooleanField(
        label='Print date stamp', required=False, initial=False,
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
    
    def __init__(self, params: AssetParams, sap_client):
        self.params = params
        self.sap = sap_client
        
        self.anla_rows = []
        self.anlb_by_key = {}
        self.anlc_by_key = {}
        self.anlp_by_key = {}
        self.anlp_nafap = {}
        self.anlp_start = {}
        self.anlv_by_key = {}
        self.anlz_by_key = {}
        self.anlbzw_by_key = {}
        self.t087t_by_ord = {}
        self.lifnr_name: dict[str, str] = {}  # LIFNR -> NAME1 (gop LFA1+ADRC)
        self.t093b_currency = {}
        # ANEP adjustment: tong ANBTR cua nam bao cao xay ra SAU period (BZDAT > period_end)
        # key = (ANLN1, ANLN2, AFABE) -> Decimal. Dung de loai transaction chua toi period
        # khoi z_val (acquisition value), khop logic ANLCV/FI_AA_VALUES_CALCULATE.
        self.anep_future_adj: dict[tuple, Decimal] = {}
        self.anep_bzdat_by_lnran: dict[tuple, str] = {}
        # ANEA write-back: tong NAFAV cua retirement (BZDAT <= period_end) -> cong vao dep.
        self.anea_writeback: dict[tuple, Decimal] = {}
        
        self.rows: list[AssetRow] = []
        self.summary = AssetSummary()
    
    def execute(self) -> AssetReportData:
        log.info(f"[ZFV0007] Start - bukrs={self.params.bukrs} "
                 f"period={self.params.gjahr}/{self.params.month}")
        
        self._load_currencies()
        
        self._load_anla()
        if not self.anla_rows:
            return AssetReportData(
                has_data=False,
                error_message=f"Khong tim thay asset nao cho company {self.params.bukrs}",
                bukrs=self.params.bukrs,
            )
        
        self._load_anlb()
        self._load_anlc()
        self._load_anlp()
        self._load_anep()
        self._load_anea()
        self._load_anlv()
        self._load_anlz()
        self._load_anlbzw()
        self._load_t087t()
        self._load_vendor_names()
        
        self._build_rows()
        
        if not self.rows:
            return AssetReportData(
                has_data=False,
                error_message="Khong co asset nao co value (Z_VAL/SRV_DEP/SRV_NET/PCV_DEP/PCV_NET)",
                bukrs=self.params.bukrs,
            )
        
        self._build_summary()
        
        return self._build_report_data()
    
    # ---------------------------------------------------------------
    # Loaders
    # ---------------------------------------------------------------
    
    def _load_currencies(self):
        """T093B → currency per depreciation area."""
        self.t093b_currency = AssetMasterService.get_currencies(
            self.sap,
            bukrs=self.params.bukrs,
            afabe_list=[self.params.afab_srv, self.params.afab_pcv],
        )
        log.info(f"[ZFV0007] Currencies: SRV={self.t093b_currency.get(self.params.afab_srv)}, "
                 f"PCV={self.t093b_currency.get(self.params.afab_pcv)}")
    
    def _load_anla(self):
        """Load assets matching all filters.
        
        Strategy: load all assets cho BUKRS (with probe_optional cho V010 missing fields),
        roi filter Python-side cho SELECT-OPTIONS (ANLN1/ANLN2/ANLKL/LIFNR/KOSTL/STORT)
        va date ranges (AKTIV/ADATU).
        """
        # Fields needed: core + optional (probe will skip missing fields in V010)
        fields = [
            'BUKRS', 'ANLN1', 'ANLN2', 'ANLKL', 'TXT50', 'TXA50',
            'AKTIV', 'LIFNR', 'MENGE', 'MEINS',
            # Optional - may not exist in V010 S/4HANA (moved to ANLZ)
            'LIEFE', 'STORT', 'RAUMN', 'KOSTL', 'ORD41', 'ORD43',
            'XSTIL', 'XAFABCH', 'ADATU', 'DEAKT', 'XLOEV',
        ]
        
        rows = AssetMasterService.get_assets(
            self.sap,
            bukrs=self.params.bukrs,
            fields=fields,
            probe_optional=True,
        )
        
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
        
        def _fmt_date(d):
            return d.strftime('%Y%m%d') if d else ''
        
        aktiv_from = _fmt_date(self.params.aktiv_from)
        aktiv_to = _fmt_date(self.params.aktiv_to)
        adatu_from = _fmt_date(self.params.adatu_from)
        adatu_to = _fmt_date(self.params.adatu_to)
        
        # Filter Python-side - SELECT-OPTIONS semantics
        def _matches_options(value, options):
            if not options:
                return True
            for sign, opt, low, high in options:
                if opt == 'BT':
                    if low <= value <= high:
                        return True
                elif opt == 'GE':
                    if value >= low:
                        return True
                elif opt == 'LE':
                    if value <= (high or low):
                        return True
                else:  # EQ
                    if value == low:
                        return True
            return False
        
        filtered = []
        for r in rows:
            if not _matches_options(r.get('ANLN1', '').strip(), anln1_opts):
                continue
            if not _matches_options(r.get('ANLN2', '').strip(), anln2_opts):
                continue
            if not _matches_options(r.get('ANLKL', '').strip(), anlkl_opts):
                continue
            if not _matches_options(r.get('LIFNR', '').strip(), lifnr_opts):
                continue
            if not _matches_options(r.get('KOSTL', '').strip(), kostl_opts):
                continue
            if not _matches_options(r.get('STORT', '').strip(), stort_opts):
                continue
            
            aktiv = r.get('AKTIV', '').strip()
            if aktiv_from and aktiv and aktiv < aktiv_from:
                continue
            if aktiv_to and aktiv and aktiv > aktiv_to:
                continue
            
            adatu = r.get('ADATU', '').strip()
            if adatu_from and adatu and adatu < adatu_from:
                continue
            if adatu_to and adatu and adatu > adatu_to:
                continue
            
            filtered.append(r)
        
        self.anla_rows = filtered
        log.info(f"[ZFV0007] ANLA loaded: {len(filtered)} assets (from {len(rows)} raw)")
    
    def _load_anlb(self):
        """Load depreciation terms cho 2 areas."""
        self.anlb_by_key = AssetMasterService.get_depreciation_terms(
            self.sap,
            bukrs=self.params.bukrs,
            afabe_list=[self.params.afab_srv, self.params.afab_pcv],
        )
        log.info(f"[ZFV0007] ANLB loaded: {len(self.anlb_by_key)} records")
    
    def _load_anlc(self):
        """Load asset values cho fiscal year."""
        self.anlc_by_key = AssetTransactionService.get_cumulative_values(
            self.sap,
            bukrs=self.params.bukrs,
            gjahr=self.params.gjahr,
            afabe_list=[self.params.afab_srv, self.params.afab_pcv],
        )
        log.info(f"[ZFV0007] ANLC loaded: {len(self.anlc_by_key)} records")
        
    
    def _load_anlp(self):
        """Load ANLP (periodic depreciation) - SUM theo (asset, area, period).
        
        ANLP co the co NHIEU ban ghi cho cung (ANLN1, ANLN2, AFABER, PERAF):
          - AFBNR (sequence/run number): 1 period co the chay depreciation nhieu lan
            (run thuong + run dieu chinh). VD asset mua giua ky: period 1 co AFBNR=1
            (catch-up nhieu thang) + AFBNR=2 (dieu chinh) -> phai CONG ca hai.
          - LNANL (sub-record): 1 transaction co the tach thanh nhieu dong.
        
        Code cu dung key (ANLN1,ANLN2,AFABER,PERAF) luu 1 record -> ban ghi sau GHI DE
        ban ghi truoc -> bo sot AFBNR=2 / LNANL=1 -> dep YTD sai (vd asset 1011000271
        period 1 co AFBNR 1=-383.26 va 2=+193.15; chi lay 1 -> du ~1 thang).
        
        Fix: load TAT CA ban ghi (khong filter AFBNR), CONG DON NAFAZ vao key
        (ANLN1, ANLN2, AFABER, PERAF). Luu dict {key: {'NAFAZ': tong}} de tuong thich
        cach dung cu (_sum_anlp_for_year va mon doc .get('NAFAZ')).
        """
        self.anlp_by_key = {}
        self.anlp_nafap = {}      # (anln1,anln2,afaber) -> NAFAP (planned ca nam)
        self.anlp_start = {}      # (anln1,anln2,afaber) -> period dau tien co ANLP (int)
        period_int = int(self.params.month)
        period_list = [str(p).zfill(3) for p in range(1, period_int + 1)]
        afaber_list = [self.params.afab_srv, self.params.afab_pcv]
        
        # Load truc tiep, KHONG filter AFBNR (de lay het cac run + sub-record).
        # NAFAP = planned ordinary dep CA NAM (giong nhau moi period) - dung de tinh
        # planned dep cho period CHUA chay depreciation run.
        anlp_fields = [
            'BUKRS', 'ANLN1', 'ANLN2', 'GJAHR',
            'PERAF', 'AFBNR', 'AFABER', 'NAFAZ', 'NAFAP',
        ]
        from reports.sap_client import WhereConditionBuilder
        builder = WhereConditionBuilder()
        conditions = [
            builder.eq('BUKRS', [self.params.bukrs]),
            builder.eq('GJAHR', [self.params.gjahr]),
            builder.eq('PERAF', period_list),
            builder.eq('AFABER', afaber_list),
        ]
        where = builder.merge(conditions)
        try:
            rows = self.sap.read_table('ANLP', anlp_fields, where=where)
        except Exception as e:
            log.warning(f"[ZFV0007] ANLP load failed: {str(e)[:120]}")
            self.anlp_by_key = {}
            return
        
        sum_by_key: dict[tuple, Decimal] = {}
        nafap_by_period: dict[tuple, Decimal] = {}  # (anln1,anln2,afaber,peraf) -> sum NAFAP cac SNo
        for r in rows:
            anln1 = (r.get('ANLN1', '') or '').strip()
            anln2 = (r.get('ANLN2', '') or '').strip()
            afaber = (r.get('AFABER', '') or '').strip()
            peraf = (r.get('PERAF', '') or '').strip()
            if not anln1 or not peraf:
                continue
            nafaz = parse_decimal(r.get('NAFAZ', '0'))
            key = (anln1, anln2, afaber, peraf)
            sum_by_key[key] = sum_by_key.get(key, Decimal('0')) + nafaz
            # NAFAP: SUM cac SNo (LNANL) trong cung period (asset co nhieu sub-record,
            # moi sub-record co NAFAP rieng - phai cong het giong NAFAZ).
            nafap_by_period[key] = nafap_by_period.get(key, Decimal('0')) + parse_decimal(r.get('NAFAP', '0'))
            # start period = period nho nhat co ANLP
            akey = (anln1, anln2, afaber)
            try:
                p_int = int(peraf)
                if akey not in self.anlp_start or p_int < self.anlp_start[akey]:
                    self.anlp_start[akey] = p_int
            except ValueError:
                pass
        
        # NAFAP cua asset = sum NAFAP cac SNo cua period START (planned ca nam, giong
        # nhau moi period nhung khac theo SNo nen phai sum trong 1 period).
        for (anln1, anln2, afaber, peraf), nafap_sum in nafap_by_period.items():
            akey = (anln1, anln2, afaber)
            start = self.anlp_start.get(akey)
            if start is not None and int(peraf) == start:
                self.anlp_nafap[akey] = nafap_sum
        
        # Luu dict tuong thich: {key: {'NAFAZ': tong da cong don}}
        self.anlp_by_key = {k: {'NAFAZ': v} for k, v in sum_by_key.items()}
        log.info(
            f"[ZFV0007] ANLP loaded: {len(rows)} raw rows -> "
            f"{len(self.anlp_by_key)} (asset,area,period) keys (NAFAZ summed)"
        )
    
    def _load_anep(self):
        """Load ANEP (asset line items - RAW table) de tinh chinh xac z_val theo period.
        
        Van de: ANLC.ANSWL la transaction CA NAM (gom acquisition + retirement cua
        nam bao cao). Khi z_val = KANSW + ANSWL, neu transaction xay ra SAU period
        bao cao (vd retire BZDAT=01.05 = period 2, dang xem period 1) thi ANSWL da
        cong/tru nham transaction chua toi period -> z_val sai.
        
        ABAP dung view ANLCV (qua FI_AA_VALUES_CALCULATE) tinh ANSW_GJE chi den period
        yeu cau, dua tren ANEP.BZDAT <= ngay cuoi period. Ta tai tao chinh xac bang
        cach: tong ANBTR cua nam bao cao co BZDAT > period_end (transaction "tuong lai"
        so voi period) -> TRU khoi (KANSW + ANSWL):
        
            z_val = KANSW + ANSWL - sum(ANEP.ANBTR nam nay co BZDAT > period_end)
        
        Cong thuc nay dung cho CA HAI tinh huong:
          - retire BZDAT > period_end: tru ANSWL retirement (giu gross z_val)
          - retire BZDAT <= period_end: adj=0, z_val = KANSW+ANSWL (da tru retirement)
        
        QUAN TRONG: dung ANEP THO (RFC-readable, da kiem qua SE16), KHONG dung ANEPV
        (view, khong RFC-readable tren V010). query_anep co san trong sap_client nhung
        default fields khong co BZDAT -> truyen fields rieng.
        
        Asset khong co transaction nam nay -> adj=0 -> z_val giu nguyen (an toan).
        """
        self.anep_future_adj = {}
        self.anep_bzdat_by_lnran = {}  # (anln1,anln2,afabe,lnran) -> BZDAT, de join ANEA
        period_end = self._period_end_date()
        if not period_end:
            log.info("[ZFV0007] ANEP skipped: khong xac dinh duoc period_end")
            return
        
        # ANEP raw fields - PHAI co BZDAT (Asset Value Date) de so voi period_end,
        # ANBTR (transaction amount, signed), AFABE (area), LNRAN (de join ANEA).
        anep_fields = [
            'BUKRS', 'ANLN1', 'ANLN2', 'GJAHR', 'AFABE',
            'LNRAN', 'BWASL', 'ANBTR', 'BZDAT',
        ]
        try:
            rows = query_anep(
                self.sap,
                bukrs=self.params.bukrs,
                gjahr=self.params.gjahr,
                afabe_list=[self.params.afab_srv, self.params.afab_pcv],
                fields=anep_fields,
            )
        except Exception as e:
            log.warning(
                f"[ZFV0007] ANEP load failed ({e}); z_val retirement co the sai "
                f"cho asset thanh ly."
            )
            return
        
        if not rows:
            log.info("[ZFV0007] ANEP rong (khong co transaction nam bao cao).")
            return
        
        future_count = 0
        for r in rows:
            anln1 = (r.get('ANLN1', '') or '').strip()
            anln2 = (r.get('ANLN2', '') or '').strip()
            afabe = (r.get('AFABE', '') or '').strip()
            lnran = (r.get('LNRAN', '') or '').strip()
            bzdat = (r.get('BZDAT', '') or '').strip()
            if not anln1:
                continue
            # Luu BZDAT theo LNRAN de _load_anea join (biet transaction xay ra khi nao)
            if lnran:
                self.anep_bzdat_by_lnran[(anln1, anln2, afabe, lnran)] = bzdat
            # z_val adjustment: tinh transaction xay ra SAU ngay cuoi period
            if not bzdat or bzdat <= period_end:
                continue
            anbtr = r.get('ANBTR', Decimal('0'))
            if not isinstance(anbtr, Decimal):
                anbtr = parse_decimal(anbtr)
            key = (anln1, anln2, afabe)
            self.anep_future_adj[key] = self.anep_future_adj.get(key, Decimal('0')) + anbtr
            future_count += 1
        
        log.info(
            f"[ZFV0007] ANEP loaded: {len(rows)} rows, "
            f"{future_count} transaction sau period -> "
            f"{len(self.anep_future_adj)} asset-area dieu chinh z_val "
            f"(cutoff={period_end})"
        )
    
    def _load_anea(self):
        """Load ANEA (proportional values) de lay WRITE-BACK khau hao khi thanh ly.
        
        Khi asset thanh ly giua nam, phan accumulated depreciation tuong ung duoc
        HOAN LAI (write-back). ANEA luu phan nay o 2 field, deu thuoc "ordinary dep":
          - NAFAV = "Ordinary dep. PY" (Prior Year): dep luy ke cac nam TRUOC, hoan lai.
          - NAFAL = "Ordinary dep. CY" (Current Year): dep cua NAM HIEN TAI den luc
            thanh ly, cung hoan lai.
        Ca hai KHONG co trong ANLP (ANLP chi co khau hao ke hoach theo period, deu am).
        
        ABAP: SRV_DEP = ANLCV-AFA_GJE = sum(ANLP.NAFAZ) + (NAFAV + NAFAL) cua retirement.
        Vi du asset 1003013268: ANLP=-1579.37, NAFAV=+17648.57, NAFAL=+608.57
        -> dep = +16677.77 (DUONG, khop SAP).
        
        Chi cong cua transaction da xay ra (BZDAT <= period_end), join ANEA voi ANEP
        qua LNRAN de biet BZDAT.
        """
        self.anea_writeback = {}  # (anln1,anln2,afabe) -> sum (NAFAV + NAFAL)
        period_end = self._period_end_date()
        if not period_end:
            return
        try:
            from reports.sap_client import query_anea
            rows = query_anea(
                self.sap,
                bukrs=self.params.bukrs,
                gjahr=self.params.gjahr,
                afabe_list=[self.params.afab_srv, self.params.afab_pcv],
                fields=['BUKRS', 'ANLN1', 'ANLN2', 'GJAHR', 'LNRAN', 'AFABE',
                        'NAFAV', 'NAFAL'],
            )
        except Exception as e:
            log.warning(f"[ZFV0007] ANEA load failed ({e}); write-back retirement bo qua.")
            return
        
        if not rows:
            log.info("[ZFV0007] ANEA rong (khong co write-back).")
            return
        
        applied = 0
        for r in rows:
            anln1 = (r.get('ANLN1', '') or '').strip()
            anln2 = (r.get('ANLN2', '') or '').strip()
            afabe = (r.get('AFABE', '') or '').strip()
            lnran = (r.get('LNRAN', '') or '').strip()
            if not anln1:
                continue
            # Write-back = ordinary dep PY (NAFAV) + ordinary dep CY (NAFAL)
            nafav = parse_decimal(r.get('NAFAV', '0'))
            nafal = parse_decimal(r.get('NAFAL', '0'))
            wb = nafav + nafal
            if wb == 0:
                continue
            # Chi cong write-back cua transaction da xay ra (BZDAT <= period_end).
            bzdat = self.anep_bzdat_by_lnran.get((anln1, anln2, afabe, lnran), '')
            if bzdat and bzdat > period_end:
                continue  # transaction tuong lai - chua phan anh tai period N
            key = (anln1, anln2, afabe)
            self.anea_writeback[key] = self.anea_writeback.get(key, Decimal('0')) + wb
            applied += 1
        
        log.info(
            f"[ZFV0007] ANEA loaded: {len(rows)} rows, {applied} write-back applied -> "
            f"{len(self.anea_writeback)} asset-area co write-back retirement"
        )
    
    def _load_anlv(self):
        """Load ANLV insurance - service tu filter latest BDATU per asset."""
        self.anlv_by_key = AssetMasterService.get_insurance(
            self.sap,
            bukrs=self.params.bukrs,
        )
        log.info(f"[ZFV0007] ANLV loaded: {len(self.anlv_by_key)} records")
    
    def _load_anlz(self):
        """
        Load ANLZ - time-dependent allocation (Cost Center, Location, Room).
        
        Trong V010 system, cac fields KOSTL/STORT/RAUMN nam o ANLZ chu khong phai ANLA.
        """
        self.anlz_by_key = AssetMasterService.get_time_dep_allocation(
            self.sap,
            bukrs=self.params.bukrs,
        )
        log.info(f"[ZFV0007] ANLZ loaded: {len(self.anlz_by_key)} records")
    
    def _load_anlbzw(self):
        """Load PCV base value percentage (with BZWPRZ integer recovery)."""
        self.anlbzw_by_key = AssetTransactionService.get_base_value_pct(
            self.sap,
            bukrs=self.params.bukrs,
            afabe=self.params.afab_pcv,
            bgjahr='9999',
        )
        log.info(f"[ZFV0007] ANLBZW loaded: {len(self.anlbzw_by_key)} records")
    
    def _load_t087t(self):
        """Load evaluation group 3 short texts."""
        self.t087t_by_ord = EvalGroupTextService.get_texts(
            self.sap,
            ordnr=DEFAULT_ORDNR_3,
            spras='E',
        )
        log.info(f"[ZFV0007] T087T loaded: {len(self.t087t_by_ord)} records")
    
    def _load_vendor_names(self):
        """Load vendor names via AssetMasterService (LFA1 + ADRC, latest DATE_FROM).
        
        Service tra ve dict {LIFNR: NAME1} truc tiep (da gop LFA1->ADRNR->ADRC NAME1
        va filter latest DATE_FROM). Don gian hon so voi cu (2 dict lfa1_adrnr + adrc_name1).
        """
        lifnrs = set()
        for row in self.anla_rows:
            lifnr = row.get('LIFNR', '').strip()
            if lifnr:
                lifnrs.add(lifnr)
        
        if not lifnrs:
            return
        
        self.lifnr_name = AssetMasterService.get_vendor_names(
            self.sap, lifnr_list=sorted(lifnrs),
        )
        log.info(f"[ZFV0007] Vendor names: {len(self.lifnr_name)} resolved")
    
    # ---------------------------------------------------------------
    # Build rows
    # ---------------------------------------------------------------
    
    def _period_end_date(self) -> str:
        """Ngay cuoi (YYYYMMDD) cua period bao cao, theo lich tai chinh Nhat.
        
        Period 1 = April. Period p:
          - 1..9  : calendar month = p + 3, nam = gjahr
          - 10..12: calendar month = p - 9, nam = gjahr + 1
        Dung de loc asset capitalize SAU period bao cao (chua active).
        """
        from calendar import monthrange
        try:
            gjahr = int(self.params.gjahr)
            period = int(self.params.month)
        except (ValueError, TypeError):
            return ''
        if 1 <= period <= 9:
            cy, cm = gjahr, period + 3
        elif 10 <= period <= 12:
            cy, cm = gjahr + 1, period - 9
        else:
            return ''
        last = monthrange(cy, cm)[1]
        return f"{cy:04d}{cm:02d}{last:02d}"
    
    def _build_rows(self):
        # ABAP ZRFV0007 (GET ANLAV LATE) chi co MOT dieu kien bo dong:
        #   CHECK NOT Z_VAL  IS INITIAL
        #    OR   NOT SRV_DEP IS INITIAL
        #    OR   NOT SRV_NET IS INITIAL
        #    OR   NOT PCV_DEP IS INITIAL
        #    OR   NOT PCV_NET IS INITIAL.
        # Tuc: giu dong neu BAT KY mot trong cac gia tri tren khac 0.
        #
        # ABAP KHONG loc theo DEAKT (deactivation) hay XLOEV (deletion flag):
        #  - Asset da thanh ly nhung con accumulated dep van duoc liet ke
        #    (z_val != 0) -> truoc day bi skip nham vi dieu kien DEAKT.
        #
        # LUU Y: dieu kien dung srv_DEP/pcv_DEP (current YTD theo period),
        # KHONG dung srv_AFA/pcv_AFA (accumulated tu nhieu nam) - khop ABAP.
        #
        # Loc cap-date: asset capitalize SAU period bao cao chua active.
        # Trong ABAP, view ANLCV tra ANSW_GJE=0 cho asset chua toi period nen
        # chung tu roi qua keep-condition. Python lay KANSW tho (gia tri cuoi
        # nam) nen z_val != 0 -> phai loc tuong minh theo AKTIV de khop SAP.
        period_end = self._period_end_date()
        skipped_zero = 0
        skipped_future = 0
        
        for anla_row in self.anla_rows:
            aktiv = anla_row.get('AKTIV', '').strip()
            if period_end and aktiv and aktiv > period_end:
                skipped_future += 1
                continue
            
            asset_row = self._build_asset_row(anla_row)
            
            if (asset_row.z_val == 0 and
                asset_row.srv_dep == 0 and asset_row.srv_net == 0 and
                asset_row.pcv_dep == 0 and asset_row.pcv_net == 0):
                skipped_zero += 1
                continue
            
            self.rows.append(asset_row)
        
        log.info(
            f"[ZFV0007] _build_rows: {len(self.rows)} included | "
            f"skipped: {skipped_zero} zero-values, "
            f"{skipped_future} capitalized-after-period (cutoff={period_end})"
        )
    
    def _build_asset_row(self, anla: dict) -> AssetRow:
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
        
        menge_raw = anla.get('MENGE', '0')
        try:
            row.menge = parse_decimal(menge_raw)
        except Exception:
            row.menge = Decimal('0')
        
        if row.lifnr:
            row.name1 = self.lifnr_name.get(row.lifnr, '')
        if not row.name1:
            row.name1 = anla.get('LIEFE', '').strip()
        
        anlv = self.anlv_by_key.get((anln1, anln2))
        if anlv:
            row.vsart = anlv.get('VSART', '').strip()
        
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
        
        if row.ord43:
            row.ordtx = self.t087t_by_ord.get(row.ord43, '')
        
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
        
        anlc_srv = self.anlc_by_key.get((anln1, anln2, self.params.afab_srv))
        anlc_pcv = self.anlc_by_key.get((anln1, anln2, self.params.afab_pcv))
        
        period_padded = str(int(self.params.month)).zfill(3)
        anlp_srv_curr = self.anlp_by_key.get((anln1, anln2, self.params.afab_srv, period_padded))
        anlp_pcv_curr = self.anlp_by_key.get((anln1, anln2, self.params.afab_pcv, period_padded))
        
        period_int = int(self.params.month)
        
        if anlc_srv:
            srv_waers = self.t093b_currency.get(self.params.afab_srv)
            
            kansw_srv = self._dec(anlc_srv.get('KANSW', '0'), srv_waers)
            answl_srv = self._dec(anlc_srv.get('ANSWL', '0'), srv_waers)
            row.z_val = self._compute_zval(
                anln1, anln2, self.params.afab_srv,
                kansw_srv, answl_srv, srv_waers,
            )
            
            knafa_fy_start = self._dec(anlc_srv.get('KNAFA', '0'), srv_waers)
            
            # YTD depreciation = ABAP CALC_REC-SRV_DEP = ANLCV-AFA_GJE
            #   = khau hao cua NAM HIEN TAI tinh den period yeu cau.
            # ANLCV la view khong RFC-readable nen ta tai tao AFA_GJE = tong
            # ANLP.NAFAZ tu period 1 den period N.
            #
            # Da kiem chung tren du lieu V010: tai moi period, SAP dep_srv
            # == tong ANLP.NAFAZ period 1..N (4992/4992 asset khop).
            #
            # KHONG dung ANLC.NAFAG: NAFAG la "ordinary depreciation POSTED
            # to-date" (luy ke cac thang da chay depreciation run tinh den luc
            # chay report) -> gay double-count khi report chay sau period yeu
            # cau. Voi asset DA HET KHAU HAO (khong con ANLP nam nay), NAFAG
            # van giu gia tri posted lich su != 0 -> neu dung lam fallback se
            # ra dep != 0 trong khi SAP dep = 0. Do do KHONG fallback NAFAG:
            # khong co ANLP nam nay nghia la khong khau hau nam nay -> dep = 0.
            srv_anlp_sum = self._sum_anlp_for_year(anln1, anln2, self.params.afab_srv)
            srv_ytd_dep = srv_anlp_sum
            
            # KHONG cap dep theo remaining_book: ABAP lay thang ANLCV-AFA_GJE
            # (= tong ANLP.NAFAZ). Asset thanh ly co write-back lam dep DUONG
            # (hoan khau hao) - cap se pha gia tri nay. Tin tuong sum ANLP.
            
            row.srv_dep = srv_ytd_dep
            row.srv_afa = knafa_fy_start + srv_ytd_dep
            row.srv_net = row.z_val + row.srv_afa
            row.srv_bchwrt = row.z_val + knafa_fy_start
            
            # Asset thanh ly HET trong/truoc period: z_val (ANSW_GJE) ve 0.
            # Theo ABAP, retirement xoa CA acquisition lan accumulated dep nen
            # BCHWRT_GJE=0 va AFA_LFDP=0 -> net=0, afa=0. KNAFA (dep dau ky) khong
            # tu ve 0 trong ANLC, nen ta ep ve 0 khi gross da bi retire het.
            # Da kiem chung tren SAP: khong ton tai asset z_val=0 ma afa!=0.
            if row.z_val == 0:
                row.srv_dep = Decimal('0')
                row.srv_afa = Decimal('0')
                row.srv_net = Decimal('0')
                row.srv_bchwrt = Decimal('0')
        
        if anlc_pcv:
            pcv_waers = self.t093b_currency.get(self.params.afab_pcv)
            
            kansw_pcv = self._dec(anlc_pcv.get('KANSW', '0'), pcv_waers)
            answl_pcv = self._dec(anlc_pcv.get('ANSWL', '0'), pcv_waers)
            kansw_total_pcv = self._compute_zval(
                anln1, anln2, self.params.afab_pcv,
                kansw_pcv, answl_pcv, pcv_waers,
            )
            knafa_fy_start_pcv = self._dec(anlc_pcv.get('KNAFA', '0'), pcv_waers)
            
            # YTD depreciation cho PCV - cung logic nhu SRV (xem giai thich tren).
            # Luon dung tong ANLP period 1..N, khong fallback NAFAG.
            pcv_anlp_sum = self._sum_anlp_for_year(anln1, anln2, self.params.afab_pcv)
            pcv_ytd_dep = pcv_anlp_sum
            
            # KHONG cap (xem giai thich khoi SRV).
            
            row.pcv_dep = pcv_ytd_dep
            row.pcv_afa = knafa_fy_start_pcv + pcv_ytd_dep
            row.pcv_net = kansw_total_pcv + row.pcv_afa
            row.pcv_bchwrt = kansw_total_pcv + knafa_fy_start_pcv
            
            # Asset thanh ly het (z_val PCV ve 0) -> afa/net/bchwrt = 0 (xem SRV).
            if kansw_total_pcv == 0:
                row.pcv_dep = Decimal('0')
                row.pcv_afa = Decimal('0')
                row.pcv_net = Decimal('0')
                row.pcv_bchwrt = Decimal('0')
        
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
                    
                    if rfc_bzwprz >= 1:
                        real_bzwprz = rfc_bzwprz
                    else:
                        expected_integer = (pcv_total_months * 100) // 36
                        decimal_part = rfc_bzwprz - int(rfc_bzwprz)
                        real_bzwprz = Decimal(expected_integer) + decimal_part
                    
                    raw_val = row.z_val * real_bzwprz / Decimal('100')
                    row.pcv_bzwprz = raw_val.quantize(Decimal('0.01'), rounding=ROUND_HALF_DOWN)
            except (ValueError, TypeError):
                pass
        
        return row
    
    def _sum_anlp_for_year(self, anln1: str, anln2: str, afaber: str) -> Decimal:
        """Khau hao nam hien tai den period N (= ABAP ANLCV-AFA_GJE).
        
        ABAP tinh PLANNED depreciation den period N, KE CA period chua chay
        depreciation run. Vi du chay report FY2026 period 3 vao thang 6/2026 khi run
        thang 6 CHUA chay: ANLP chi co period 1,2 nhung SAP bao cao 3 thang (planned).
        
        Logic:
          - Period DA chay run: dung NAFAZ thuc te (chinh xac, da post).
          - Period CHUA run: bu planned_monthly = NAFAP / so_thang_con_lai.
            NAFAP la planned ordinary dep cho SO THANG CON LAI cua useful life trong nam
            (KHONG phai luon 12 thang - asset sap het khau hao co the chi con vai thang).
            so_thang_con_lai = round(NAFAP / NAFAZ_thang_dau).
          - Asset THANH LY (co write-back ANEA): sum(NAFAZ) + write-back.
        
        VD asset 1005000903 (con 4 thang): NAFAP=-561.09, NAFAZ/thang=-140.27.
          so_thang=round(561.09/140.27)=4. planned_monthly=-561.09/4=-140.27.
          P3: sum(P1,P2)=-280.55 + planned P3(-140.27) = -420.82 (khop SAP).
        """
        from decimal import ROUND_HALF_DOWN, ROUND_HALF_UP
        period_int = int(self.params.month)
        waers = self.t093b_currency.get(afaber)
        akey = (anln1, anln2, afaber)
        
        # NAFAZ thuc te + thu thap period co ANLP + NAFAZ thang dau
        actual = Decimal('0')
        present_periods = set()
        first_nafaz = None
        for p in range(1, period_int + 1):
            anlp = self.anlp_by_key.get((anln1, anln2, afaber, str(p).zfill(3)))
            if anlp:
                v = self._dec(anlp.get('NAFAZ', '0'), waers)
                actual += v
                present_periods.add(p)
                if first_nafaz is None:
                    first_nafaz = v
        
        wb = self.anea_writeback.get(akey)
        if wb:
            # Asset thanh ly: khau hao thuc te + write-back (hoan dep).
            return actual + self._apply_waers(wb, waers)
        
        start = self.anlp_start.get(akey)
        if start is None:
            return actual  # khong co ANLP -> 0 (het khau hao / chua active)
        
        # Period KY VONG [start..N]. Period chua run = trong khoang nay nhung khong co ANLP.
        missing = [p for p in range(start, period_int + 1) if p not in present_periods]
        if not missing:
            return actual  # da chay run du -> NAFAZ thuc te (giu chinh xac P1/P12)
        
        # Co period chua run -> tinh PLANNED tong tu start den N (round 1 lan).
        # months_left = so thang con lai cua useful life trong nam = round(NAFAP/NAFAZ_thang).
        # planned = NAFAP * (so thang tu start den N) / months_left.
        nafap = self.anlp_nafap.get(akey)
        if nafap is None or not first_nafaz or first_nafaz == 0:
            # Khong suy duoc -> dung NAFAZ thang dau lam planned monthly.
            pm = first_nafaz if first_nafaz else Decimal('0')
            return actual + pm * len(missing)
        nafap_w = self._apply_waers(nafap, waers)
        months_left = int((nafap_w / first_nafaz).to_integral_value(rounding=ROUND_HALF_DOWN))
        if months_left <= 0:
            return actual + first_nafaz * len(missing)
        # PLANNED cho period chua run: theo phan bo cumulative cua SAP.
        # dep tu (last_run+1) den N = cum_planned(N) - cum_planned(last_run),
        # voi cum_planned(p) = round(NAFAP * min(p,months_left) / months_left).
        # min(p,months_left): asset het useful life giua nam khong khau hao qua months_left.
        last_run = max(present_periods) if present_periods else (start - 1)
        def cum_planned(p: int) -> Decimal:
            pp = min(p, months_left)
            return (nafap_w * pp / months_left).quantize(
                Decimal('0.01'), rounding=ROUND_HALF_UP)
        planned_part = cum_planned(period_int) - cum_planned(last_run)
        return actual + planned_part
    
    def _dec(self, raw, waers: str | None) -> Decimal:
        if isinstance(raw, Decimal):
            val = raw
        else:
            try:
                val = parse_decimal(str(raw))
            except Exception:
                return Decimal('0')
        
        if waers and waers in ZERO_DECIMAL_CURRENCIES:
            val = val * 100
        
        return val
    
    def _apply_waers(self, val: Decimal, waers: str | None) -> Decimal:
        """Nhan x100 cho VND/JPY (gia tri da la Decimal, chi can scale tien te).
        
        Dung cho gia tri da parse Decimal (vd ANEP adjustment) ma can ap cung quy
        tac zero-decimal currency nhu _dec, nhung khong parse lai tu raw.
        """
        if waers and waers in ZERO_DECIMAL_CURRENCIES:
            return val * 100
        return val
    
    def _compute_zval(
        self, anln1: str, anln2: str, afabe: str,
        kansw: Decimal, answl: Decimal, waers: str | None,
    ) -> Decimal:
        """Tinh z_val (= ABAP ANLCV-ANSW_GJE) cho 1 asset/area tai period bao cao.
        
        ANLC luu KANSW (cumulative gross) + ANSWL (transactions CA NAM). z_val phai
        phan anh acquisition value tinh DEN period yeu cau, khong gom transaction
        xay ra sau period.
        
        Cong thuc (khop ABAP/ANLCV qua FI_AA_VALUES_CALCULATE):
        
            z_val = KANSW + ANSWL - sum(ANEP.ANBTR nam nay co BZDAT > period_end)
        
        ANEP adjustment (self.anep_future_adj) chua tong transaction cua nam bao cao
        co BZDAT > period_end (xay ra SAU period dang xem). Tru chung di de chi giu
        transaction den period N. Dung cho MOI tinh huong:
          - acquisition/retirement BZDAT <= period_end: adj=0, z_val = KANSW+ANSWL.
          - retirement BZDAT > period_end (vd retire period 2, xem period 1):
            adj = ANSWL retirement -> z_val = KANSW+ANSWL-adj = KANSW (giu gross).
          - acquisition BZDAT > period_end (mua period sau, xem period truoc):
            adj = acquisition -> z_val = KANSW+ANSWL-adj (loai acquisition chua toi).
        
        Asset khong co transaction tuong lai -> adj=0 -> z_val = KANSW + ANSWL.
        """
        adj = self.anep_future_adj.get((anln1, anln2, afabe), Decimal('0'))
        adj = self._apply_waers(adj, waers)
        return kansw + answl - adj
    
    def _build_summary(self):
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
        try:
            comp_info = CompanyInfoService.get(self.sap, self.params.bukrs)
            # CompanyInfoService.get tra ve CompanyInfo dataclass voi .name attr
            company_name = comp_info.name if comp_info else ''
        except Exception:
            company_name = ''
        
        try:
            period_int = int(self.params.month)
            gjahr_int = int(self.params.gjahr)
            
            fiscal_month_map = [
                None,
                ('April',     0),
                ('May',       0),
                ('June',      0),
                ('July',      0),
                ('August',    0),
                ('September', 0),
                ('October',   0),
                ('November',  0),
                ('December',  0),
                ('January',   1),
                ('February',  1),
                ('March',     1),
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
# REPORT - extends BaseReport
# =============================================================================

class ZFV0007Report(BaseReport):
    
    name = 'Fixed Asset Depreciation List'
    program_id = 'ZFV007'
    
    def validate(self) -> None:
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
        with SAPClient() as sap:
            company = CompanyInfoService.get(sap, self.params.bukrs)
            
            aggregator = AssetAggregator(self.params, sap)
            report_data = aggregator.execute()
            
            if not report_data.company_name:
                report_data.company_name = company.name
            
            return {'report_data': report_data}
    
    def process_data(self, raw_data: dict) -> AssetReportData:
        from django.utils import timezone
        
        data: AssetReportData = raw_data['report_data']
        
        if self.params.print_date_stamp:
            data.print_date = timezone.localtime().strftime('%d/%m/%Y %H:%M:%S')
        
        return data


# =============================================================================
# EXCEL RENDERER (unchanged - không có SAP calls)
# =============================================================================

class AssetExcelRenderer(ExcelRendererBase):
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        
        data: AssetReportData = context.data
        
        ws = workbook.create_sheet(title='Fixed Asset Depreciation')
        
        header_font = Font(bold=True, color='1F3864', size=10)
        header_fill = PatternFill('solid', fgColor='DBE5F1')
        thin_border = Border(
            left=Side(style='thin', color='A0A0A0'),
            right=Side(style='thin', color='A0A0A0'),
            top=Side(style='thin', color='A0A0A0'),
            bottom=Side(style='thin', color='A0A0A0'),
        )
        
        headers = [
            'Company Code', 'Asset Number', 'Asset Subnumber', 'Asset class',
            'Asset description', 'Asset description 2', 'Capitalization date',
            'Vendor Code', 'Supplier name', 'Quantity', 'Location', 'Room',
            'Evaluation group 3', 'Evaluation group 3 description', 'Cost Center',
            'Evaluation group 1', 'Insurance type', 'Asset shutdown',
            'Asset acquired used', 'Useful life for SRV', 'Useful life for PCV',
            'Acquisition value', 'Depreciation Base value for PCV',
            'Book value at fiscal year start for SRV',
            'Book value at fiscal year start for PCV',
            'Current accumulated depreciation for SRV',
            'Current accumulated depreciation for PCV',
            'Accumulated depreciation for SRV',
            'Accumulated depreciation for PCV',
            'Depreciation amount(month) for SRV',
            'Depreciation amount(month) for PCV',
            'Book value at fiscal year end for SRV',
            'Book value at fiscal year end for PCV',
            'fiscal Year of capitalization date',
            'Depreciation key for SRV', 'Depreciation key for PCV',
        ]
        
        for col, label in enumerate(headers, 1):
            c = ws.cell(row=1, column=col, value=label)
            c.font = header_font
            c.fill = header_fill
            c.alignment = Alignment(horizontal='center', wrap_text=True, vertical='center')
            c.border = thin_border
        ws.row_dimensions[1].height = 45
        
        def fiscal_year_of_cap(aktiv: str) -> str:
            if not aktiv or len(aktiv) < 6:
                return ''
            try:
                year = int(aktiv[0:4])
                month = int(aktiv[4:6])
                if month >= 4:
                    fy = year
                else:
                    fy = year - 1
                return str(fy)
            except (ValueError, TypeError):
                return ''
        
        def format_cap_date(aktiv: str) -> str:
            if not aktiv or len(aktiv) < 6:
                return ''
            return f"{aktiv[0:4]}/{aktiv[4:6]}"
        
        def format_life(ndjar: str, ndper: str) -> str:
            if not ndjar:
                return ''
            try:
                years = int(ndjar)
                months = int(ndper) if ndper and ndper.strip() else 0
                return f"{years:03d}/{months:02d}"
            except (ValueError, TypeError):
                return ndjar
        
        for r_idx, row in enumerate(data.rows, start=2):
            insurance_type = row.vsart if row.vsart else '01'
            asset_acquired_used = ''
            
            values = [
                row.bukrs or data.bukrs,
                row.anln1, row.anln2, row.anlkl,
                row.txt50, row.txa50,
                format_cap_date(row.aktiv),
                row.lifnr, row.name1, float(row.menge),
                row.stort, row.raumn, row.ord43, row.ordtx,
                row.kostl, row.ord41,
                insurance_type, row.xstil, asset_acquired_used,
                format_life(row.srv_ndjar, row.srv_ndper),
                format_life(row.pcv_ndjar, row.pcv_ndper),
                float(row.z_val), float(row.pcv_bzwprz),
                float(row.srv_bchwrt), float(row.pcv_bchwrt),
                float(row.srv_dep), float(row.pcv_dep),
                float(row.srv_afa), float(row.pcv_afa),
                float(row.srv_mon_dep), float(row.pcv_mon_dep),
                float(row.srv_net), float(row.pcv_net),
                fiscal_year_of_cap(row.aktiv),
                row.srv_afasl, row.pcv_afasl,
            ]
            
            for c_idx, val in enumerate(values, 1):
                c = ws.cell(row=r_idx, column=c_idx, value=val)
                c.border = thin_border
                if c_idx == 10 or (22 <= c_idx <= 33):
                    c.alignment = Alignment(horizontal='right')
                    if c_idx == 10:
                        c.number_format = '#,##0'
                    else:
                        c.number_format = '#,##0.00;-#,##0.00'
        
        if data.rows:
            total_row = 2 + len(data.rows)
            ws.cell(row=total_row, column=1, value='TOTAL').font = Font(bold=True)
            ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=21)
            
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
        
        widths = [
            10, 14, 8, 10, 32, 10, 12, 10, 28, 8, 10, 8, 10, 22, 10, 10,
            8, 8, 8, 10, 10, 15, 15, 17, 17, 17, 17, 17, 17, 16, 16,
            17, 17, 10, 8, 8,
        ]
        for i, w in enumerate(widths, 1):
            if i <= 26:
                col_letter = chr(64 + i)
            else:
                col_letter = chr(64 + (i - 1) // 26) + chr(65 + (i - 1) % 26)
            ws.column_dimensions[col_letter].width = w
        
        ws.freeze_panes = 'A2'
