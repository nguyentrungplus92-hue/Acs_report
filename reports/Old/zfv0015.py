"""
ZFV0015 - Asset Proof List (Bang ke tai san).

Port from ABAP ZRFV0015 (Tcode: ZFV015).

Title: Asset proof list
Logic: Pull asset data from ANLA/ANLAV/ANLV/ANLB/ANEK/ANEPV via Logical
       Database ADA (in ABAP). In Python, ta query rieng tung table roi join.

Output: 3 sections (Fixed / Leased / Die) x 3 modes (Master / Increase / Decrease).
  - HTML: 1 row per asset (flat, readable)
  - Excel: multi-line per asset (5-6 rows, matching SAP layout)
"""
from __future__ import annotations
import calendar as cal_mod
import logging
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from typing import Optional

from django import forms

from reports.core import (
    BaseReport, ReportContext, Renderer,
    CompanyInfoService,
    ValidationError, SAPReportError, MasterDataNotFoundError,
    ExcelRendererBase,
)


log = logging.getLogger(__name__)


# =============================================================================
# Helpers
# =============================================================================

def _japanese_period_boundaries(fiscal_year: int, period: int) -> tuple[str, str]:
    """Compute BUDAT range (YYYYMMDD strings) cho Japanese fiscal period.
    
    Japanese fiscal year bat dau April. Mapping:
      Period 01 -> April, Period 02 -> May, ..., Period 09 -> December (cung year)
      Period 10 -> January, Period 11 -> February, Period 12 -> March (year + 1)
    
    Returns: (period_start_YYYYMMDD, period_end_YYYYMMDD)
    """
    if period <= 9:
        cal_month = period + 3  # period 1 -> month 4 (April)
        cal_year = fiscal_year
    else:
        cal_month = period - 9  # period 10 -> month 1 (January next year)
        cal_year = fiscal_year + 1
    last_day = cal_mod.monthrange(cal_year, cal_month)[1]
    return (
        f'{cal_year:04d}{cal_month:02d}01',
        f'{cal_year:04d}{cal_month:02d}{last_day:02d}',
    )


# =============================================================================
# Constants - Asset class lists (theo ABAP CON_FIXED_REC/CON_LEASED_REC/CON_DIE_REC)
# =============================================================================
# Fixed assets
CON_FIXED = [
    '00001001',  # BUILDING
    '00001002',  # STRUCTURES
    '00001003',  # MACHINERY AND EQUIPMENT
    '00001004',  # VEHICLES
    '00001005',  # OFFICE EQUIPMENT
    '00001006',  # LAND
    '00001007',  # CONSTRUCTION IN PROGRESS
    '00001101',  # PATENTS
    '00001104',  # LAND USE RIGHTS
    '00001105',  # FACILITY UTILIZATION RIGHTS
    '00001106',  # SOFTWARE
]

# Leased assets
CON_LEASED = [
    '00001203',  # LEASED MACHINERY
    '00001204',  # LEASED VEHICLES
    '00001205',  # LEASED TOOLS
]

# Die assets
CON_DIE = [
    '00001011',  # Die
]

# Depreciation areas
CON_AFABE1 = '01'  # SRV (Statutory Reporting in Vietnam)
CON_AFABE2 = '30'  # PCV (Parent Company Vietnam reporting)

# Mode constants
MODE_MASTER = 'master'      # PA-SKBN1: Master check list
MODE_INCREASE = 'increase'  # PA-SKBN2 + PA-INCRE: Transaction Increase
MODE_DECREASE = 'decrease'  # PA-SKBN2 + PA-DECRE: Transaction Decrease

# Division constants
DIV_FIXED = 'fixed'
DIV_LEASED = 'leased'
DIV_DIE = 'die'


# =============================================================================
# Params dataclass
# =============================================================================
@dataclass
class AssetProofParams:
    """Selection screen params for ZFV0015."""
    bukrs: str = 'V010'
    
    # Date selection - 2 modes (period OR date range)
    date_mode: str = 'period'        # 'period' or 'date_range'
    ryear: int = 2026
    monat: int = 1
    date_from: Optional[date] = None  # for date_range mode
    date_to: Optional[date] = None
    
    # Master divisions (multi-select)
    incl_fixed: bool = True
    incl_leased: bool = True
    incl_die: bool = True
    
    # Custom asset class filter (optional override per division)
    anlkl_filter: list[str] = field(default_factory=list)  # restrict ANLKL
    
    # Processing mode
    proof_mode: str = MODE_MASTER  # MODE_MASTER / MODE_INCREASE / MODE_DECREASE
    # If proof_mode == proof_list, also load increase / decrease:
    incl_increase: bool = False
    incl_decrease: bool = False


class AssetProofParamsForm(forms.Form):
    """Django form for selection screen."""
    
    bukrs = forms.CharField(
        max_length=4, required=True, label='Company Code',
        initial='V010',
    )
    
    date_mode = forms.ChoiceField(
        choices=[('period', 'Period (Fiscal Year + Period)'),
                 ('date_range', 'Date range')],
        required=True, initial='period', label='Date selection',
    )
    ryear = forms.IntegerField(
        required=False, label='Fiscal Year',
        initial=2026, min_value=1900, max_value=2100,
    )
    monat = forms.IntegerField(
        required=False, label='Fiscal Period',
        initial=1, min_value=1, max_value=12,
    )
    date_from = forms.DateField(
        required=False, label='Date from',
        widget=forms.DateInput(attrs={'type': 'date'}),
    )
    date_to = forms.DateField(
        required=False, label='Date to',
        widget=forms.DateInput(attrs={'type': 'date'}),
    )
    
    # Master divisions
    incl_fixed = forms.BooleanField(
        required=False, initial=True, label='Fixed assets')
    incl_leased = forms.BooleanField(
        required=False, initial=True, label='Leased assets')
    incl_die = forms.BooleanField(
        required=False, initial=True, label='Die assets')
    
    # Processing mode
    proof_mode = forms.ChoiceField(
        choices=[
            (MODE_MASTER, 'Master check list'),
            ('proof', 'Transaction proof list'),
        ],
        required=True, initial=MODE_MASTER, label='Processing division',
    )
    incl_increase = forms.BooleanField(
        required=False, initial=False, label='Increase transaction')
    incl_decrease = forms.BooleanField(
        required=False, initial=False, label='Decrease transaction')
    
    def clean_bukrs(self):
        return (self.cleaned_data.get('bukrs') or '').strip().upper()
    
    def clean(self):
        cd = super().clean()
        
        # Validate date selection
        date_mode = cd.get('date_mode')
        if date_mode == 'period':
            if not cd.get('ryear') or not cd.get('monat'):
                raise forms.ValidationError(
                    'Fiscal Year + Period la bat buoc khi chon Period mode.'
                )
        elif date_mode == 'date_range':
            if not cd.get('date_from'):
                raise forms.ValidationError(
                    'Date from la bat buoc khi chon Date range mode.'
                )
        
        # Validate master division
        if not (cd.get('incl_fixed') or cd.get('incl_leased') or cd.get('incl_die')):
            raise forms.ValidationError(
                'Phai chon it nhat 1 master division (Fixed/Leased/Die).'
            )
        
        # Validate proof mode
        proof_mode = cd.get('proof_mode')
        if proof_mode == 'proof':
            if not (cd.get('incl_increase') or cd.get('incl_decrease')):
                raise forms.ValidationError(
                    'Khi chon Transaction proof list, phai check it nhat 1 trong '
                    'Increase hoac Decrease.'
                )
        return cd


# =============================================================================
# Data dataclasses
# =============================================================================
@dataclass
class AssetRow:
    """1 row data cho 1 asset (gop het fields tu ANLAV + ANLV + ANLB + ANEK + ANEPV)."""
    # ANLAV core
    bukrs: str = ''
    anlkl: str = ''
    anln1: str = ''
    anln2: str = ''
    aktiv: str = ''         # capitalization date YYYYMMDD
    txt50: str = ''         # description 1
    txa50: str = ''         # description 2
    invnr: str = ''         # inventory number
    invzu: str = ''         # supplementary inventory spec (for Die)
    menge: Decimal = Decimal('0')  # quantity
    meins: str = ''         # unit of measure
    gplab: str = ''         # planned retirement date
    bstdt: str = ''         # purchase order date
    kostl: str = ''         # cost center
    stort: str = ''         # location
    msfak: str = ''         # shift factor
    xstil: str = ''         # 'Shutdown' or ''
    ord43: str = ''         # eval group 3
    lifnr: str = ''         # vendor
    liefe: str = ''         # vendor name
    herst: str = ''         # manufacturer
    xafabch: str = ''       # 'Used'/'New'
    typbz: str = ''         # asset type
    vsart: str = ''         # insurance type (from ANLV)
    vmgli: str = ''         # property classification
    
    # ANLAV - leasing fields
    leafi: str = ''         # leasing company
    lname: str = ''         # leasing company name
    lvtnr: str = ''         # leasing agreement no
    lvdat: str = ''         # leasing agreement date
    lkdat: str = ''         # notice date
    leabg: str = ''         # lease start date
    leart: str = ''         # leasing type
    lbasw: Decimal = Decimal('0')  # base value
    lkauf: Decimal = Decimal('0')  # purchase price
    leanz: int = 0          # number of payments
    legeb: Decimal = Decimal('0')  # lease payment
    
    # ANLB - depreciation per area
    afasl01: str = ''       # SRV dep. key
    ndjar01: int = 0        # SRV useful life years
    ndper01: int = 0        # SRV periods
    afasl02: str = ''       # PCV dep. key
    ndjar02: int = 0        # PCV useful life years
    ndper02: int = 0        # PCV periods
    
    # ANEK + ANEPV (Transaction proof list mode)
    bwasl: str = ''         # transaction type code
    bwatxt: str = ''        # transaction type text
    bzdat: str = ''         # asset value date
    budat: str = ''         # posting date
    bldat: str = ''         # document date
    belnr: str = ''         # accounting doc number
    stblg: str = ''         # reverse doc number
    anbtr: Decimal = Decimal('0')   # amount posted
    dmbtr01: Decimal = Decimal('0') # book value SRV
    dmbtr02: Decimal = Decimal('0') # book value PCV
    lnran: str = ''         # sequential no (for uniqueness)
    
    # Helper: dedup key
    def dedup_key(self) -> tuple:
        return (self.bukrs, self.anln1, self.anln2, self.belnr, self.lnran)


@dataclass
class AssetSection:
    """1 section (Fixed / Leased / Die) trong report."""
    division: str           # DIV_FIXED / DIV_LEASED / DIV_DIE
    mode: str               # MODE_MASTER / MODE_INCREASE / MODE_DECREASE
    title: str              # 'Fixed asset proof list' etc.
    list_kind_text: str     # '<Master check list>' or '<Increase transaction>'
    rows: list[AssetRow] = field(default_factory=list)


@dataclass
class AssetProofData:
    """Output data structure cho renderer."""
    sections: list[AssetSection] = field(default_factory=list)
    waers_srv: str = ''     # T093B for AFABE=01
    waers_pcv: str = ''     # T093B for AFABE=30


# =============================================================================
# Helper functions
# =============================================================================
def _fmt_date(yyyymmdd: str) -> str:
    """SAP date YYYYMMDD -> DD/MM/YYYY"""
    if not yyyymmdd or len(yyyymmdd) != 8 or yyyymmdd == '00000000':
        return ''
    return f"{yyyymmdd[6:8]}/{yyyymmdd[4:6]}/{yyyymmdd[0:4]}"


def _to_decimal(v) -> Decimal:
    if v is None or v == '':
        return Decimal('0')
    try:
        return Decimal(str(v).strip())
    except Exception:
        return Decimal('0')


def _to_int(v) -> int:
    if v is None or v == '':
        return 0
    try:
        return int(str(v).strip() or 0)
    except Exception:
        return 0


# =============================================================================
# Aggregator
# =============================================================================
class AssetProofAggregator:
    """
    Aggregate asset data into sections theo division x mode.
    
    Pattern ABAP LIST_OUTPUT_CTL_RTN: 3 outer loops (Fixed/Leased/Die),
    moi loop check mode (Master/Increase/Decrease) va apply filter.
    """
    
    def __init__(
        self,
        params: AssetProofParams,
        anlav_rows: list[dict],
        anlv_map: dict[tuple, str],
        anlb_map: dict[tuple, dict],
        anek_rows: list[dict],
        anepv_rows: list[dict],
        tabwt_map: dict[str, str],
        lfa1_names: dict[str, str],
        bkpf_reverse: dict[str, str],
        waers_srv: str,
        waers_pcv: str,
        asset_fi_doc_map: dict[tuple, str] = None,
    ):
        self.params = params
        self.anlav_rows = anlav_rows
        self.anlv_map = anlv_map
        self.anlb_map = anlb_map
        self.anek_rows = anek_rows
        self.anepv_rows = anepv_rows
        self.tabwt_map = tabwt_map
        self.lfa1_names = lfa1_names
        self.bkpf_reverse = bkpf_reverse
        self.asset_fi_doc_map = asset_fi_doc_map or {}
        self.waers_srv = waers_srv
        self.waers_pcv = waers_pcv
        
        # Build helpful indexes
        # ANLAV by (bukrs, anln1, anln2) for fast lookup
        self.anlav_by_key: dict[tuple, dict] = {}
        for r in anlav_rows:
            key = (
                (r.get('BUKRS', '') or '').strip(),
                (r.get('ANLN1', '') or '').strip(),
                (r.get('ANLN2', '') or '').strip(),
            )
            self.anlav_by_key[key] = r
        
        # ANEK by (bukrs, anln1, anln2, gjahr, lnran)
        self.anek_by_key: dict[tuple, dict] = {}
        for r in anek_rows:
            key = (
                (r.get('BUKRS', '') or '').strip(),
                (r.get('ANLN1', '') or '').strip(),
                (r.get('ANLN2', '') or '').strip(),
                (r.get('GJAHR', '') or '').strip(),
                (r.get('LNRAN', '') or '').strip(),
            )
            self.anek_by_key[key] = r
    
    def aggregate(self) -> AssetProofData:
        """Return all sections by division x mode."""
        data = AssetProofData(
            waers_srv=self.waers_srv,
            waers_pcv=self.waers_pcv,
        )
        
        # Build sections based on params
        divisions_modes: list[tuple[str, str, list[str]]] = []
        # (division, mode, anlkl_filter_list)
        
        if self.params.incl_fixed:
            if self.params.proof_mode == MODE_MASTER:
                divisions_modes.append((DIV_FIXED, MODE_MASTER, CON_FIXED))
            else:  # proof
                if self.params.incl_increase:
                    divisions_modes.append((DIV_FIXED, MODE_INCREASE, CON_FIXED))
                if self.params.incl_decrease:
                    divisions_modes.append((DIV_FIXED, MODE_DECREASE, CON_FIXED))
        
        if self.params.incl_leased:
            if self.params.proof_mode == MODE_MASTER:
                divisions_modes.append((DIV_LEASED, MODE_MASTER, CON_LEASED))
            else:
                if self.params.incl_increase:
                    divisions_modes.append((DIV_LEASED, MODE_INCREASE, CON_LEASED))
                if self.params.incl_decrease:
                    divisions_modes.append((DIV_LEASED, MODE_DECREASE, CON_LEASED))
        
        if self.params.incl_die:
            if self.params.proof_mode == MODE_MASTER:
                divisions_modes.append((DIV_DIE, MODE_MASTER, CON_DIE))
            else:
                if self.params.incl_increase:
                    divisions_modes.append((DIV_DIE, MODE_INCREASE, CON_DIE))
                if self.params.incl_decrease:
                    divisions_modes.append((DIV_DIE, MODE_DECREASE, CON_DIE))
        
        for division, mode, anlkl_list in divisions_modes:
            section = self._build_section(division, mode, anlkl_list)
            data.sections.append(section)
        
        return data
    
    def _build_section(
        self, division: str, mode: str, anlkl_list: list[str],
    ) -> AssetSection:
        """Build 1 section."""
        title_map = {
            DIV_FIXED: 'Fixed asset proof list',
            DIV_LEASED: 'Leased asset proof list',
            DIV_DIE: 'Die asset proof list',
        }
        list_kind_map = {
            MODE_MASTER: '<Master check list>',
            MODE_INCREASE: '<Increase transaction>',
            MODE_DECREASE: '<Decrease transaction>',
        }
        section = AssetSection(
            division=division, mode=mode,
            title=title_map.get(division, 'Asset proof list'),
            list_kind_text=list_kind_map.get(mode, ''),
        )
        
        if mode == MODE_MASTER:
            # Master check list: iterate ANLAV
            for r in self.anlav_rows:
                anlkl = (r.get('ANLKL', '') or '').strip()
                if anlkl not in anlkl_list:
                    continue
                row = self._build_asset_row_from_anlav(r)
                section.rows.append(row)
            # Sort by ANLKL, ANLN1, ANLN2
            section.rows.sort(key=lambda x: (x.anlkl, x.anln1, x.anln2))
        
        else:
            # Proof list: iterate ANEPV (transactions)
            # Group ANEPV by (bukrs, anln1, anln2, belnr, lnran), and combine SRV+PCV records
            tx_map: dict[tuple, dict] = {}
            # Diagnostic counters
            anek_hits = 0
            anek_misses = 0
            sample_missing_keys = []
            sample_anek_keys = list(self.anek_by_key.keys())[:3]
            
            for r in self.anepv_rows:
                bukrs = (r.get('BUKRS', '') or '').strip()
                anln1 = (r.get('ANLN1', '') or '').strip()
                anln2 = (r.get('ANLN2', '') or '').strip()
                gjahr = (r.get('GJAHR', '') or '').strip()
                lnran = (r.get('LNRAN', '') or '').strip()
                afabe = (r.get('AFABE', '') or '').strip()
                anbtr = _to_decimal(r.get('ANBTR'))
                nafav = _to_decimal(r.get('NAFAV'))
                bwasl = (r.get('BWASL', '') or '').strip()
                belnr = (r.get('BELNR', '') or '').strip()
                
                # Skip 0 amounts
                if anbtr == 0:
                    continue
                
                # ANLAV check - asset must exist and be in our class filter
                anlav_rec = self.anlav_by_key.get((bukrs, anln1, anln2))
                if not anlav_rec:
                    continue
                if (anlav_rec.get('ANLKL', '') or '').strip() not in anlkl_list:
                    continue
                
                # Mode filter (increase / decrease)
                if mode == MODE_INCREASE and anbtr <= 0:
                    continue
                if mode == MODE_DECREASE and anbtr >= 0:
                    continue
                
                key = (bukrs, anln1, anln2, gjahr, lnran)
                if key not in tx_map:
                    # New transaction row
                    row = self._build_asset_row_from_anlav(anlav_rec)
                    row.bwasl = bwasl
                    row.bwatxt = self.tabwt_map.get(bwasl, '')
                    
                    # row.belnr = ANEP.BELNR by default (correct for Fixed assets
                    # where ANEP.BELNR is already the FI doc number, vd '0400000016').
                    # For Die (BWASL=341), ANEP.BELNR la internal asset doc - need
                    # lookup BSEG to get FI doc number.
                    row.belnr = belnr  # Default: ANEP.BELNR
                    
                    # BSEG lookup: most specific match first (anln1, anln2, bwasl)
                    fi_belnr = self.asset_fi_doc_map.get((anln1, anln2, bwasl))
                    if not fi_belnr:
                        # Fallback: (anln1, anln2) only
                        fi_belnr = self.asset_fi_doc_map.get((anln1, anln2))
                    if fi_belnr:
                        row.belnr = fi_belnr
                    
                    row.anbtr = anbtr
                    row.lnran = lnran
                    
                    # ANEK info - chi lay BZDAT/BUDAT/BLDAT (theo ABAP ZRFV0015 goc).
                    anek_rec = self.anek_by_key.get(key)
                    if anek_rec:
                        anek_hits += 1
                        row.bzdat = (anek_rec.get('BZDAT', '') or '').strip()
                        row.budat = (anek_rec.get('BUDAT', '') or '').strip()
                        row.bldat = (anek_rec.get('BLDAT', '') or '').strip()
                        
                        # Sample logging cho first 2 transactions per section
                        if anek_hits <= 2:
                            anek_belnr_dbg = (anek_rec.get('BELNR','') or '').strip()
                            bseg_specific = self.asset_fi_doc_map.get((anln1, anln2, bwasl), '<no specific>')
                            bseg_general = self.asset_fi_doc_map.get((anln1, anln2), '<no general>')
                            log.info(
                                f"  Sample ({division}/{mode}): "
                                f"anln1={anln1} bwasl={bwasl} "
                                f"ANEP.BELNR={belnr!r} "
                                f"ANEK.BELNR={anek_belnr_dbg!r} "
                                f"BSEG_specific={bseg_specific!r} "
                                f"BSEG_general={bseg_general!r} "
                                f"-> row.belnr={row.belnr!r}"
                            )
                    else:
                        anek_misses += 1
                        if len(sample_missing_keys) < 3:
                            sample_missing_keys.append(key)
                    
                    # Reverse doc - dung BELNR FI thuc (row.belnr da update tu ANEK)
                    row.stblg = self.bkpf_reverse.get(row.belnr, '')
                    
                    tx_map[key] = {'row': row, 'srv_done': False, 'pcv_done': False}
                
                slot = tx_map[key]
                row = slot['row']
                
                # Book value = ANBTR + NAFAV
                book_value = anbtr + nafav
                if afabe == CON_AFABE1 and not slot['srv_done']:
                    row.dmbtr01 = book_value
                    slot['srv_done'] = True
                elif afabe == CON_AFABE2 and not slot['pcv_done']:
                    row.dmbtr02 = book_value
                    slot['pcv_done'] = True
            
            # Skip transactions not posted in our period (ANEK BUDAT filter already in load,
            # but verify ANEK exists for this transaction)
            for key, slot in tx_map.items():
                if key in self.anek_by_key:
                    section.rows.append(slot['row'])
            
            # Sort by BELNR, ANLKL, ANLN1, ANLN2
            section.rows.sort(key=lambda x: (x.belnr, x.anlkl, x.anln1, x.anln2))
            
            # Diagnostic summary
            log.info(
                f"  ANEK lookup ({division}/{mode}): "
                f"{anek_hits} hits, {anek_misses} misses"
            )
            if sample_missing_keys:
                log.info(f"  Sample missing ANEK keys: {sample_missing_keys}")
                log.info(f"  Sample ANEK keys in index: {sample_anek_keys}")
        
        log.info(f"AssetProof section {division}/{mode}: {len(section.rows)} rows")
        return section
    
    def _build_asset_row_from_anlav(self, anlav_rec: dict) -> AssetRow:
        """Build base AssetRow from ANLAV + ANLV + ANLB + LFA1 data."""
        bukrs = (anlav_rec.get('BUKRS', '') or '').strip()
        anln1 = (anlav_rec.get('ANLN1', '') or '').strip()
        anln2 = (anlav_rec.get('ANLN2', '') or '').strip()
        
        row = AssetRow(
            bukrs=bukrs,
            anlkl=(anlav_rec.get('ANLKL', '') or '').strip(),
            anln1=anln1,
            anln2=anln2,
            aktiv=(anlav_rec.get('AKTIV', '') or '').strip(),
            txt50=(anlav_rec.get('TXT50', '') or '').strip(),
            txa50=(anlav_rec.get('TXA50', '') or '').strip(),
            invnr=(anlav_rec.get('INVNR', '') or '').strip(),
            invzu=(anlav_rec.get('INVZU', '') or '').strip(),
            menge=_to_decimal(anlav_rec.get('MENGE')),
            meins=(anlav_rec.get('MEINS', '') or '').strip(),
            gplab=(anlav_rec.get('GPLAB', '') or '').strip(),
            bstdt=(anlav_rec.get('BSTDT', '') or '').strip(),
            kostl=(anlav_rec.get('KOSTL', '') or '').strip(),
            stort=(anlav_rec.get('STORT', '') or '').strip(),
            msfak=(anlav_rec.get('MSFAK', '') or '').strip(),
            ord43=(anlav_rec.get('ORD43', '') or '').strip(),
            lifnr=(anlav_rec.get('LIFNR', '') or '').strip(),
            herst=(anlav_rec.get('HERST', '') or '').strip(),
            typbz=(anlav_rec.get('TYPBZ', '') or '').strip(),
            vmgli=(anlav_rec.get('VMGLI', '') or '').strip(),
            leafi=(anlav_rec.get('LEAFI', '') or '').strip(),
            lvtnr=(anlav_rec.get('LVTNR', '') or '').strip(),
            lvdat=(anlav_rec.get('LVDAT', '') or '').strip(),
            lkdat=(anlav_rec.get('LKDAT', '') or '').strip(),
            leabg=(anlav_rec.get('LEABG', '') or '').strip(),
            leart=(anlav_rec.get('LEART', '') or '').strip(),
            lbasw=_to_decimal(anlav_rec.get('LBASW')),
            lkauf=_to_decimal(anlav_rec.get('LKAUF')),
            leanz=_to_int(anlav_rec.get('LEANZ')),
            legeb=_to_decimal(anlav_rec.get('LEGEB')),
        )
        
        # Shutdown
        if (anlav_rec.get('XSTIL', '') or '').strip():
            row.xstil = 'Shutdown'
        
        # New / Used
        xafabch = (anlav_rec.get('XAFABCH', '') or '').strip()
        if xafabch == 'X':
            row.xafabch = 'Used'
        elif xafabch == 'Y':
            row.xafabch = ''
        else:
            row.xafabch = 'New'
        
        # Vendor name
        row.liefe = self.lfa1_names.get(row.lifnr, '')
        # Leasing company name
        if row.leafi:
            row.lname = self.lfa1_names.get(row.leafi, '')
        
        # Insurance type (ANLV)
        row.vsart = self.anlv_map.get((bukrs, anln1, anln2), '')
        
        # Depreciation - SRV (01)
        anlb_srv = self.anlb_map.get((bukrs, anln1, anln2, CON_AFABE1))
        if anlb_srv:
            row.afasl01 = anlb_srv['AFASL']
            row.ndjar01 = _to_int(anlb_srv['NDJAR'])
            row.ndper01 = _to_int(anlb_srv['NDPER'])
        
        # Depreciation - PCV (30)
        anlb_pcv = self.anlb_map.get((bukrs, anln1, anln2, CON_AFABE2))
        if anlb_pcv:
            row.afasl02 = anlb_pcv['AFASL']
            row.ndjar02 = _to_int(anlb_pcv['NDJAR'])
            row.ndper02 = _to_int(anlb_pcv['NDPER'])
        
        return row


# =============================================================================
# Main Report class
# =============================================================================
class AssetProofReport(BaseReport):
    name = 'Asset Proof List'
    program_id = 'ZRFV0015'
    
    def __init__(self, params: AssetProofParams, renderer: Renderer,
                 user_context: dict = None, **kwargs):
        super().__init__(params=params, renderer=renderer)
        self.user_context = user_context or {}
        self._company_info = None
    
    def validate(self):
        p = self.params
        if not p.bukrs:
            raise ValidationError('Company Code la bat buoc.')
        if p.date_mode == 'period':
            if not p.ryear or not p.monat:
                raise ValidationError('Period mode: ryear + monat la bat buoc.')
            if not (1 <= p.monat <= 12):
                raise ValidationError('Fiscal Period phai trong khoang 1-12.')
        elif p.date_mode == 'date_range':
            if not p.date_from:
                raise ValidationError('Date range: date_from la bat buoc.')
        
        if not (p.incl_fixed or p.incl_leased or p.incl_die):
            raise ValidationError('Phai chon it nhat 1 master division.')
        
        if p.proof_mode != MODE_MASTER and not (p.incl_increase or p.incl_decrease):
            raise ValidationError(
                'Khi chon proof list, phai check it nhat 1 trong Increase/Decrease.'
            )
    
    def fetch_data(self):
        # NOTE: Cac functions _zfv015 dung ten rieng de tranh xung dot voi
        # Section 10 (ZRFV0007) da co get_anlv_data, get_anlb_data, get_t093b_currency
        # voi semantics khac.
        from reports.sap_client import (
            SAPClient,
            get_anlav_data,
            get_anlv_data_zfv015,
            get_anlb_data_zfv015,
            get_anek_data, get_anepv_data,
            get_t093b_data_zfv015,
            get_tabwt_data, get_lfa1_with_names,
            get_bkpf_reverse_docs, get_bseg_asset_fi_docs,
        )
        
        p = self.params
        
        # Build asset class filter based on enabled divisions
        anlkl_filter: list[str] = []
        if p.incl_fixed:
            anlkl_filter.extend(CON_FIXED)
        if p.incl_leased:
            anlkl_filter.extend(CON_LEASED)
        if p.incl_die:
            anlkl_filter.extend(CON_DIE)
        
        with SAPClient() as sap:
            # 1. Company info
            self._company_info = CompanyInfoService.get(sap, p.bukrs)
            self.context.metadata['company'] = self._company_info
            
            # 2. T093B - currency per dep area
            t093b_map = get_t093b_data_zfv015(sap, p.bukrs)
            waers_srv = t093b_map.get(CON_AFABE1, '')
            waers_pcv = t093b_map.get(CON_AFABE2, '')
            
            # 3. TABWT - transaction type texts
            tabwt_map = get_tabwt_data(sap, spras='E')
            
            # 4. ANLAV - asset master records
            anlav_rows = get_anlav_data(sap, p.bukrs, anlkl_list=anlkl_filter)
            
            # 5. ANLV - insurance
            anlv_map = get_anlv_data_zfv015(sap, p.bukrs)
            
            # 6. ANLB - depreciation (SRV + PCV)
            anlb_map = get_anlb_data_zfv015(
                sap, p.bukrs,
                afabe_list=[CON_AFABE1, CON_AFABE2],
            )
            
            # 7. ANEK + ANEPV - only if proof list mode
            anek_rows = []
            anepv_rows = []
            bkpf_reverse: dict[str, str] = {}
            asset_fi_doc_map: dict[tuple, str] = {}
            if p.proof_mode != MODE_MASTER:
                # Determine GJAHR + MONAT
                gjahr = str(p.ryear) if p.date_mode == 'period' else None
                monat = f'{p.monat:02d}' if p.date_mode == 'period' else None
                
                if not gjahr:
                    # Date range mode: derive year from date_from
                    if p.date_from:
                        gjahr = str(p.date_from.year)
                        monat = f'{p.date_from.month:02d}'
                
                if gjahr:
                    # Load ANEK WITHOUT any period filter:
                    # Mot so transactions co BUDAT khac period (vd: posted last day
                    # of previous month but assigned to current period via MONAT).
                    # Load ALL ANEK for year de ensure ANEK lookup always finds record.
                    anek_rows = get_anek_data(sap, p.bukrs, gjahr)
                    log.info(
                        f"ANEK loaded (all year, no period filter): {len(anek_rows)} rows"
                    )
                    
                    anepv_rows = get_anepv_data(
                        sap, p.bukrs, gjahr,
                        afabe_list=[CON_AFABE1, CON_AFABE2],
                    )
                    
                    # BSEG lookup: map asset transactions -> FI doc number.
                    # V010 S/4HANA: ANEK.BELNR va ANEP.BELNR la internal asset doc.
                    # FI doc that su nam trong BSEG (link qua ANLN1+ANLN2).
                    # 
                    # TOI UU: BSEG query cuc lon, mat ~130s/batch. Chi query cho assets
                    # co ANEP.BELNR la INTERNAL doc (need FI lookup), skip Fixed assets
                    # da co BELNR = FI doc roi.
                    # Heuristic: internal asset doc (sequential 1-99999) co len(lstrip('0')) <= 5,
                    #            FI doc range (04XX, 40XX...) co len(lstrip('0')) >= 8.
                    def _needs_bseg_lookup(belnr: str) -> bool:
                        return bool(belnr) and len(belnr.lstrip('0')) <= 5
                    
                    all_anln1 = {
                        (r.get('ANLN1', '') or '').strip()
                        for r in anepv_rows if r.get('ANLN1')
                    }
                    anln1_list = sorted({
                        (r.get('ANLN1', '') or '').strip()
                        for r in anepv_rows
                        if r.get('ANLN1') and _needs_bseg_lookup(
                            (r.get('BELNR', '') or '').strip()
                        )
                    })
                    skipped = len(all_anln1) - len(anln1_list)
                    log.info(
                        f"BSEG lookup: needed for {len(anln1_list)} assets, "
                        f"skipped {skipped} (ANEP.BELNR already FI doc pattern)"
                    )
                    if anln1_list:
                        asset_fi_doc_map = get_bseg_asset_fi_docs(
                            sap, p.bukrs, gjahr, anln1_list,
                        )
                    
                    # BKPF reverse docs (STBLG) - dung danh sach FI doc numbers
                    # tu BSEG mapping (sau khi resolve), fallback ANEP.BELNR.
                    fi_belnr_set = set()
                    for r in anepv_rows:
                        anln1 = (r.get('ANLN1', '') or '').strip()
                        anln2 = (r.get('ANLN2', '') or '').strip()
                        bwasl = (r.get('BWASL', '') or '').strip()
                        ap_belnr = (r.get('BELNR', '') or '').strip()
                        # Try BSEG mapping first
                        fi_doc = asset_fi_doc_map.get((anln1, anln2, bwasl))
                        if not fi_doc:
                            fi_doc = asset_fi_doc_map.get((anln1, anln2))
                        if not fi_doc:
                            fi_doc = ap_belnr
                        if fi_doc:
                            fi_belnr_set.add(fi_doc)
                    if fi_belnr_set:
                        bkpf_reverse = get_bkpf_reverse_docs(
                            sap, p.bukrs, gjahr, sorted(fi_belnr_set),
                        )
            
            # 8. LFA1 + ADRC for vendor + leasing company names
            lifnr_set: set[str] = set()
            for r in anlav_rows:
                lf = (r.get('LIFNR', '') or '').strip()
                if lf:
                    lifnr_set.add(lf)
                lea = (r.get('LEAFI', '') or '').strip()
                if lea:
                    lifnr_set.add(lea)
            lfa1_names = get_lfa1_with_names(
                sap, sorted(lifnr_set),
                valid_date=date.today().strftime('%Y%m%d'),
            )
        
        return (anlav_rows, anlv_map, anlb_map, anek_rows, anepv_rows,
                tabwt_map, lfa1_names, bkpf_reverse, asset_fi_doc_map,
                waers_srv, waers_pcv)
    
    def process_data(self, raw_data):
        (anlav_rows, anlv_map, anlb_map, anek_rows, anepv_rows,
         tabwt_map, lfa1_names, bkpf_reverse, asset_fi_doc_map,
         waers_srv, waers_pcv) = raw_data
        
        agg = AssetProofAggregator(
            params=self.params,
            anlav_rows=anlav_rows,
            anlv_map=anlv_map,
            anlb_map=anlb_map,
            anek_rows=anek_rows,
            anepv_rows=anepv_rows,
            tabwt_map=tabwt_map,
            lfa1_names=lfa1_names,
            bkpf_reverse=bkpf_reverse,
            asset_fi_doc_map=asset_fi_doc_map,
            waers_srv=waers_srv,
            waers_pcv=waers_pcv,
        )
        
        data = agg.aggregate()
        
        total_rows = sum(len(s.rows) for s in data.sections)
        if total_rows == 0:
            raise MasterDataNotFoundError(
                'No data found for the selected criteria.'
            )
        
        # Metadata for template
        self.context.metadata['waers_srv'] = waers_srv
        self.context.metadata['waers_pcv'] = waers_pcv
        if self.params.date_mode == 'period':
            self.context.metadata['period_text'] = (
                f'Fiscal Year {self.params.ryear} Period {self.params.monat:02d}'
            )
        else:
            dt_text = self.params.date_from.strftime('%d/%m/%Y') if self.params.date_from else ''
            if self.params.date_to and self.params.date_to != self.params.date_from:
                dt_text += f' - {self.params.date_to.strftime("%d/%m/%Y")}'
            self.context.metadata['period_text'] = dt_text
        
        # Format helpers cho template
        self.context.metadata['fmt_date'] = _fmt_date
        
        return data


# =============================================================================
# HTML Renderer - 1 row per asset (flat layout)
# =============================================================================
# Reusable in views via HTMLRenderer(template_name) - implemented in views layer
# This module only defines the data structure; template handles rendering.


# =============================================================================
# Excel Renderer - multi-line per asset (matching SAP layout)
# =============================================================================
class AssetProofExcelRenderer(ExcelRendererBase):
    """
    Excel: multi-line layout matching SAP report.
    
    Mỗi asset chiếm 5 rows (Fixed/Die) or 6 rows (Leased).
    Each section has its own header + repeats per page.
    """
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
        
        data: AssetProofData = context.data
        
        if not data.sections or all(len(s.rows) == 0 for s in data.sections):
            ws = workbook.create_sheet(title='No Data')
            ws['A1'] = 'No data found for the selected criteria.'
            return
        
        # Header style
        header_font = Font(bold=True, size=10)
        header_fill = PatternFill('solid', start_color='DBE5F1')
        section_title_font = Font(bold=True, size=12, color='1F3864')
        center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
        thin = Side(style='thin', color='808080')
        border_box = Border(left=thin, right=thin, top=thin, bottom=thin)
        thick = Side(style='medium', color='1F3864')
        border_thick_bottom = Border(left=thin, right=thin, top=thin, bottom=thick)
        
        # Sheet per section
        for sec_idx, section in enumerate(data.sections):
            if not section.rows:
                continue
            
            # Sheet title - short enough for Excel limit 31 chars
            div_short = {DIV_FIXED: 'Fixed', DIV_LEASED: 'Leased', DIV_DIE: 'Die'}.get(
                section.division, section.division)
            mode_short = {MODE_MASTER: 'Master', MODE_INCREASE: 'Inc', MODE_DECREASE: 'Dec'}.get(
                section.mode, section.mode)
            sheet_name = f'{div_short}_{mode_short}'[:31]
            ws = workbook.create_sheet(title=sheet_name)
            
            # ======= Section header =======
            ws['A1'] = section.title
            ws['A1'].font = section_title_font
            ws['A2'] = section.list_kind_text
            ws['A2'].font = Font(italic=True)
            # company la CompanyInfo dataclass, khong phai dict - dung getattr
            company = context.metadata.get('company')
            bukrs_val = getattr(company, 'bukrs', '') if company else ''
            name_val = getattr(company, 'name', '') if company else ''
            ws['A3'] = f"Company: {bukrs_val} - {name_val}"
            ws['A4'] = context.metadata.get('period_text', '')
            
            # ======= Determine columns based on division/mode =======
            self._write_section_excel(
                ws, section, start_row=6,
                waers_srv=data.waers_srv, waers_pcv=data.waers_pcv,
                header_font=header_font, header_fill=header_fill,
                center_align=center_align, left_align=left_align,
                border_box=border_box, border_thick_bottom=border_thick_bottom,
            )
    
    def _write_section_excel(self, ws, section: AssetSection, start_row: int,
                              waers_srv: str, waers_pcv: str,
                              header_font, header_fill, center_align, left_align,
                              border_box, border_thick_bottom):
        """Write 1 section data: multi-line per asset."""
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
        
        is_proof = section.mode in (MODE_INCREASE, MODE_DECREASE)
        is_leased = section.division == DIV_LEASED
        is_die = section.division == DIV_DIE
        
        # ======= Column structure =======
        # Master mode: lines 2-5 (Fixed/Die) or 2-6 (Leased)
        # Proof mode: line 1 (transaction info) + lines 2-5/6 (master info)
        # Column count: ~14 wide cells
        
        col_widths = {
            1: 16, 2: 14, 3: 14, 4: 14, 5: 16, 6: 16,
            7: 14, 8: 14, 9: 14, 10: 14, 11: 14, 12: 14,
            13: 14, 14: 14,
        }
        for c, w in col_widths.items():
            ws.column_dimensions[get_column_letter(c)].width = w
        
        # Write column header
        cur_row = start_row
        
        if is_proof:
            # Line 1 header: transaction info
            headers_l1 = [
                ('Trans.type', 1), ('Trans. type name', 1),
                ('AsstVal date', 1), ('Pstng Date', 1), ('Doc.Date', 1),
                ('DocumentNo', 1), ('Reversal', 1),
                ('Acquisition value', 1),
                ('Book value SRV', 1), ('Book value PCV', 1),
            ]
            self._write_header_row(ws, cur_row, headers_l1, header_font, header_fill,
                                    center_align, border_box)
            cur_row += 1
        
        # Line 2 header: ANLAV main
        if is_die:
            headers_l2 = [
                ('Asset class', 1), ('Asset Number', 1), ('Sub-number', 1),
                ('Capitalized on', 1), ('Pl.ret.date', 1),
                ('Inventory number', 1), ('Inventory note', 1),
                ('qty./WT', 1), ('Unit', 1),
                ('Dep. key SRV', 1), ('Dep. key PCV', 1),
            ]
        else:
            headers_l2 = [
                ('Asset class', 1), ('Asset Number', 1), ('Sub-number', 1),
                ('Capitalized on', 1),
                ('Inventory number', 1),
                ('qty./WT', 1), ('Unit', 1),
                ('Dep. key SRV', 1), ('Dep. key PCV', 1),
            ]
        self._write_header_row(ws, cur_row, headers_l2, header_font, header_fill,
                                center_align, border_box)
        cur_row += 1
        
        # Line 3 header: description
        headers_l3 = [
            ('Description 1', 1), ('Description 2', 1),
            ('Useful life SRV', 1), ('Useful life PCV', 1),
        ]
        self._write_header_row(ws, cur_row, headers_l3, header_font, header_fill,
                                center_align, border_box)
        cur_row += 1
        
        # Line 4 header: cost center info
        headers_l4 = [
            ('Cost Center', 1), ('Shift factor', 1),
            ('Asset shutdown', 1), ('Eval.grp 3', 1),
        ]
        self._write_header_row(ws, cur_row, headers_l4, header_font, header_fill,
                                center_align, border_box)
        cur_row += 1
        
        # Line 5 header: vendor info
        if is_leased:
            headers_l5 = [
                ('Vendor', 1), ('Vendor name', 1),
                ('New/Used', 1),
                ('Insurance type', 1), ('Prop.classif.', 1),
            ]
        else:
            headers_l5 = [
                ('Vendor', 1), ('Vendor name', 1),
                ('Manufacturer', 1), ('New/Used', 1), ('Asset type', 1),
                ('Insurance type', 1), ('Prop.classif.', 1),
            ]
        self._write_header_row(ws, cur_row, headers_l5, header_font, header_fill,
                                center_align, border_box)
        cur_row += 1
        
        # Line 6 header (Leased only): leasing info
        if is_leased:
            headers_l6 = [
                ('Leas.comp.', 1), ('Leasing company name', 1),
                ('Agreement no.', 1), ('Agreement date', 1), ('Notice date', 1),
                ('Ls.st.date', 1), ('Leasing type', 1),
                ('Base value', 1), ('Purchase price', 1),
                ('No.paymnts', 1), ('Lease payment', 1),
            ]
            self._write_header_row(ws, cur_row, headers_l6, header_font, header_fill,
                                    center_align, border_box)
            cur_row += 1
        
        # ======= Data rows: multi-line per asset =======
        right_align = Alignment(horizontal='right', vertical='center')
        
        for asset in section.rows:
            # Line 1: transaction info (proof only)
            if is_proof:
                ws.cell(row=cur_row, column=1, value=asset.bwasl)
                ws.cell(row=cur_row, column=2, value=asset.bwatxt)
                ws.cell(row=cur_row, column=3, value=_fmt_date(asset.bzdat))
                ws.cell(row=cur_row, column=4, value=_fmt_date(asset.budat))
                ws.cell(row=cur_row, column=5, value=_fmt_date(asset.bldat))
                ws.cell(row=cur_row, column=6, value=asset.belnr)
                ws.cell(row=cur_row, column=7, value=asset.stblg)
                c_amt = ws.cell(row=cur_row, column=8, value=float(asset.anbtr))
                c_amt.number_format = '#,##0.00;-#,##0.00;'
                if asset.dmbtr01 != 0:
                    c = ws.cell(row=cur_row, column=9, value=float(asset.dmbtr01))
                    c.number_format = '#,##0.00;-#,##0.00;'
                if asset.dmbtr02 != 0:
                    c = ws.cell(row=cur_row, column=10, value=float(asset.dmbtr02))
                    c.number_format = '#,##0.00;-#,##0.00;'
                self._apply_borders(ws, cur_row, 1, 10, border_box)
                cur_row += 1
            
            # Line 2: ANLAV main
            ws.cell(row=cur_row, column=1, value=asset.anlkl)
            ws.cell(row=cur_row, column=2, value=asset.anln1)
            ws.cell(row=cur_row, column=3, value=asset.anln2)
            ws.cell(row=cur_row, column=4, value=_fmt_date(asset.aktiv))
            if is_die:
                ws.cell(row=cur_row, column=5, value=_fmt_date(asset.gplab))
                ws.cell(row=cur_row, column=6, value=asset.invnr)
                ws.cell(row=cur_row, column=7, value=asset.invzu)
                if asset.menge:
                    c = ws.cell(row=cur_row, column=8, value=float(asset.menge))
                    c.number_format = '#,##0.000'
                ws.cell(row=cur_row, column=9, value=asset.meins)
                ws.cell(row=cur_row, column=10, value=asset.afasl01)
                ws.cell(row=cur_row, column=11, value=asset.afasl02)
                self._apply_borders(ws, cur_row, 1, 11, border_box)
            else:
                ws.cell(row=cur_row, column=5, value=asset.invnr)
                if asset.menge:
                    c = ws.cell(row=cur_row, column=6, value=float(asset.menge))
                    c.number_format = '#,##0.000'
                ws.cell(row=cur_row, column=7, value=asset.meins)
                ws.cell(row=cur_row, column=8, value=asset.afasl01)
                ws.cell(row=cur_row, column=9, value=asset.afasl02)
                self._apply_borders(ws, cur_row, 1, 9, border_box)
            cur_row += 1
            
            # Line 3: descriptions + useful life
            ws.cell(row=cur_row, column=1, value=asset.txt50)
            ws.cell(row=cur_row, column=2, value=asset.txa50)
            ws.cell(row=cur_row, column=3,
                    value=f'{asset.ndjar01} / {asset.ndper01}' if asset.ndjar01 or asset.ndper01 else '')
            ws.cell(row=cur_row, column=4,
                    value=f'{asset.ndjar02} / {asset.ndper02}' if asset.ndjar02 or asset.ndper02 else '')
            self._apply_borders(ws, cur_row, 1, 4, border_box)
            cur_row += 1
            
            # Line 4: cost center
            ws.cell(row=cur_row, column=1, value=asset.kostl)
            ws.cell(row=cur_row, column=2, value=asset.msfak)
            ws.cell(row=cur_row, column=3, value=asset.xstil)
            ws.cell(row=cur_row, column=4, value=asset.ord43)
            self._apply_borders(ws, cur_row, 1, 4, border_box)
            cur_row += 1
            
            # Line 5: vendor
            ws.cell(row=cur_row, column=1, value=asset.lifnr)
            ws.cell(row=cur_row, column=2, value=asset.liefe)
            if is_leased:
                ws.cell(row=cur_row, column=3, value=asset.xafabch)
                ws.cell(row=cur_row, column=4, value=asset.vsart)
                ws.cell(row=cur_row, column=5, value=asset.vmgli)
                self._apply_borders(ws, cur_row, 1, 5, border_box)
            else:
                ws.cell(row=cur_row, column=3, value=asset.herst)
                ws.cell(row=cur_row, column=4, value=asset.xafabch)
                ws.cell(row=cur_row, column=5, value=asset.typbz)
                ws.cell(row=cur_row, column=6, value=asset.vsart)
                ws.cell(row=cur_row, column=7, value=asset.vmgli)
                self._apply_borders(ws, cur_row, 1, 7, border_box)
            cur_row += 1
            
            # Line 6 (Leased only): leasing info
            if is_leased:
                ws.cell(row=cur_row, column=1, value=asset.leafi)
                ws.cell(row=cur_row, column=2, value=asset.lname)
                ws.cell(row=cur_row, column=3, value=asset.lvtnr)
                ws.cell(row=cur_row, column=4, value=_fmt_date(asset.lvdat))
                ws.cell(row=cur_row, column=5, value=_fmt_date(asset.lkdat))
                ws.cell(row=cur_row, column=6, value=_fmt_date(asset.leabg))
                ws.cell(row=cur_row, column=7, value=asset.leart)
                if asset.lbasw:
                    c = ws.cell(row=cur_row, column=8, value=float(asset.lbasw))
                    c.number_format = '#,##0.00'
                if asset.lkauf:
                    c = ws.cell(row=cur_row, column=9, value=float(asset.lkauf))
                    c.number_format = '#,##0.00'
                ws.cell(row=cur_row, column=10, value=asset.leanz)
                if asset.legeb:
                    c = ws.cell(row=cur_row, column=11, value=float(asset.legeb))
                    c.number_format = '#,##0.00'
                self._apply_borders(ws, cur_row, 1, 11, border_box)
                cur_row += 1
            
            # Visual separator: thick bottom border on last cell of asset
            for c in range(1, 15):
                cell = ws.cell(row=cur_row - 1, column=c)
                if cell.border:
                    cell.border = border_thick_bottom
        
        # Freeze: header rows
        ws.freeze_panes = ws.cell(row=start_row + (6 if is_proof else 5), column=1)
    
    @staticmethod
    def _write_header_row(ws, row_num, headers, font, fill, align, border):
        col = 1
        for text, span in headers:
            c = ws.cell(row=row_num, column=col, value=text)
            c.font = font
            c.fill = fill
            c.alignment = align
            c.border = border
            if span > 1:
                ws.merge_cells(start_row=row_num, start_column=col,
                              end_row=row_num, end_column=col + span - 1)
            col += span
    
    @staticmethod
    def _apply_borders(ws, row_num, col_start, col_end, border):
        for c in range(col_start, col_end + 1):
            cell = ws.cell(row=row_num, column=c)
            if cell.border:
                cell.border = border
