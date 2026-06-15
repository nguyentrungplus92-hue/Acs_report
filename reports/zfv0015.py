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
    SAPClient,
    AssetMasterService, AssetTransactionService,
)


log = logging.getLogger(__name__)


# =============================================================================
# Helpers
# =============================================================================

def _japanese_period_boundaries(fiscal_year: int, period: int) -> tuple[str, str]:
    """Compute BUDAT range (YYYYMMDD strings) cho Japanese fiscal period."""
    if period <= 9:
        cal_month = period + 3
        cal_year = fiscal_year
    else:
        cal_month = period - 9
        cal_year = fiscal_year + 1
    last_day = cal_mod.monthrange(cal_year, cal_month)[1]
    return (
        f'{cal_year:04d}{cal_month:02d}01',
        f'{cal_year:04d}{cal_month:02d}{last_day:02d}',
    )


# =============================================================================
# Constants - Asset class lists
# =============================================================================
CON_FIXED = [
    '00001001', '00001002', '00001003', '00001004', '00001005',
    '00001006', '00001007', '00001101', '00001104', '00001105',
    '00001106',
]

CON_LEASED = [
    '00001203', '00001204', '00001205',
]

CON_DIE = [
    '00001011',
]

CON_AFABE1 = '01'
CON_AFABE2 = '30'

MODE_MASTER = 'master'
MODE_INCREASE = 'increase'
MODE_DECREASE = 'decrease'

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
    
    date_mode: str = 'period'
    ryear: int = 2026
    monat: int = 1
    date_from: Optional[date] = None
    date_to: Optional[date] = None
    
    incl_fixed: bool = True
    incl_leased: bool = True
    incl_die: bool = True
    
    anlkl_filter: list[str] = field(default_factory=list)
    
    proof_mode: str = MODE_MASTER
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
    
    incl_fixed = forms.BooleanField(
        required=False, initial=True, label='Fixed assets')
    incl_leased = forms.BooleanField(
        required=False, initial=True, label='Leased assets')
    incl_die = forms.BooleanField(
        required=False, initial=True, label='Die assets')
    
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
        
        if not (cd.get('incl_fixed') or cd.get('incl_leased') or cd.get('incl_die')):
            raise forms.ValidationError(
                'Phai chon it nhat 1 master division (Fixed/Leased/Die).'
            )
        
        proof_mode = cd.get('proof_mode')
        if proof_mode == 'proof':
            if not (cd.get('incl_increase') or cd.get('incl_decrease')):
                raise forms.ValidationError(
                    'Khi chon Transaction proof list, phai check it nhat 1 trong '
                    'Increase hoac Decrease.'
                )
        return cd


# =============================================================================
# Data dataclasses (unchanged)
# =============================================================================
@dataclass
class AssetRow:
    bukrs: str = ''
    anlkl: str = ''
    anln1: str = ''
    anln2: str = ''
    aktiv: str = ''
    txt50: str = ''
    txa50: str = ''
    invnr: str = ''
    invzu: str = ''
    menge: Decimal = Decimal('0')
    meins: str = ''
    gplab: str = ''
    bstdt: str = ''
    kostl: str = ''
    stort: str = ''
    msfak: str = ''
    xstil: str = ''
    ord43: str = ''
    lifnr: str = ''
    liefe: str = ''
    herst: str = ''
    xafabch: str = ''
    typbz: str = ''
    vsart: str = ''
    vmgli: str = ''
    
    leafi: str = ''
    lname: str = ''
    lvtnr: str = ''
    lvdat: str = ''
    lkdat: str = ''
    leabg: str = ''
    leart: str = ''
    lbasw: Decimal = Decimal('0')
    lkauf: Decimal = Decimal('0')
    leanz: int = 0
    legeb: Decimal = Decimal('0')
    
    afasl01: str = ''
    ndjar01: int = 0
    ndper01: int = 0
    afasl02: str = ''
    ndjar02: int = 0
    ndper02: int = 0
    
    bwasl: str = ''
    bwatxt: str = ''
    bzdat: str = ''
    budat: str = ''
    bldat: str = ''
    belnr: str = ''
    stblg: str = ''
    anbtr: Decimal = Decimal('0')
    dmbtr01: Decimal = Decimal('0')
    dmbtr02: Decimal = Decimal('0')
    lnran: str = ''
    
    def dedup_key(self) -> tuple:
        return (self.bukrs, self.anln1, self.anln2, self.belnr, self.lnran)


@dataclass
class AssetSection:
    division: str
    mode: str
    title: str
    list_kind_text: str
    rows: list[AssetRow] = field(default_factory=list)


@dataclass
class AssetProofData:
    sections: list[AssetSection] = field(default_factory=list)
    waers_srv: str = ''
    waers_pcv: str = ''


# =============================================================================
# Helper functions
# =============================================================================
def _fmt_date(yyyymmdd: str) -> str:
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
# Aggregator (UNCHANGED - no SAP calls)
# =============================================================================
class AssetProofAggregator:
    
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
        
        self.anlav_by_key: dict[tuple, dict] = {}
        for r in anlav_rows:
            key = (
                (r.get('BUKRS', '') or '').strip(),
                (r.get('ANLN1', '') or '').strip(),
                (r.get('ANLN2', '') or '').strip(),
            )
            self.anlav_by_key[key] = r
        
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
        data = AssetProofData(
            waers_srv=self.waers_srv,
            waers_pcv=self.waers_pcv,
        )
        
        divisions_modes: list[tuple[str, str, list[str]]] = []
        
        if self.params.incl_fixed:
            if self.params.proof_mode == MODE_MASTER:
                divisions_modes.append((DIV_FIXED, MODE_MASTER, CON_FIXED))
            else:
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
            for r in self.anlav_rows:
                anlkl = (r.get('ANLKL', '') or '').strip()
                if anlkl not in anlkl_list:
                    continue
                row = self._build_asset_row_from_anlav(r)
                section.rows.append(row)
            section.rows.sort(key=lambda x: (x.anlkl, x.anln1, x.anln2))
        
        else:
            tx_map: dict[tuple, dict] = {}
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
                
                if anbtr == 0:
                    continue
                
                anlav_rec = self.anlav_by_key.get((bukrs, anln1, anln2))
                if not anlav_rec:
                    continue
                if (anlav_rec.get('ANLKL', '') or '').strip() not in anlkl_list:
                    continue
                
                if mode == MODE_INCREASE and anbtr <= 0:
                    continue
                if mode == MODE_DECREASE and anbtr >= 0:
                    continue
                
                key = (bukrs, anln1, anln2, gjahr, lnran)
                if key not in tx_map:
                    row = self._build_asset_row_from_anlav(anlav_rec)
                    row.bwasl = bwasl
                    row.bwatxt = self.tabwt_map.get(bwasl, '')
                    
                    row.belnr = belnr
                    
                    fi_belnr = self.asset_fi_doc_map.get((anln1, anln2, bwasl))
                    if not fi_belnr:
                        fi_belnr = self.asset_fi_doc_map.get((anln1, anln2))
                    if fi_belnr:
                        row.belnr = fi_belnr
                    
                    row.anbtr = anbtr
                    row.lnran = lnran
                    
                    anek_rec = self.anek_by_key.get(key)
                    if anek_rec:
                        anek_hits += 1
                        row.bzdat = (anek_rec.get('BZDAT', '') or '').strip()
                        row.budat = (anek_rec.get('BUDAT', '') or '').strip()
                        row.bldat = (anek_rec.get('BLDAT', '') or '').strip()
                        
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
                    
                    row.stblg = self.bkpf_reverse.get(row.belnr, '')
                    
                    tx_map[key] = {'row': row, 'srv_done': False, 'pcv_done': False}
                
                slot = tx_map[key]
                row = slot['row']
                
                book_value = anbtr + nafav
                if afabe == CON_AFABE1 and not slot['srv_done']:
                    row.dmbtr01 = book_value
                    slot['srv_done'] = True
                elif afabe == CON_AFABE2 and not slot['pcv_done']:
                    row.dmbtr02 = book_value
                    slot['pcv_done'] = True
            
            for key, slot in tx_map.items():
                if key in self.anek_by_key:
                    section.rows.append(slot['row'])
            
            section.rows.sort(key=lambda x: (x.belnr, x.anlkl, x.anln1, x.anln2))
            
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
        
        if (anlav_rec.get('XSTIL', '') or '').strip():
            row.xstil = 'Shutdown'
        
        xafabch = (anlav_rec.get('XAFABCH', '') or '').strip()
        if xafabch == 'X':
            row.xafabch = 'Used'
        elif xafabch == 'Y':
            row.xafabch = ''
        else:
            row.xafabch = 'New'
        
        row.liefe = self.lfa1_names.get(row.lifnr, '')
        if row.leafi:
            row.lname = self.lfa1_names.get(row.leafi, '')
        
        row.vsart = self.anlv_map.get((bukrs, anln1, anln2), '')
        
        anlb_srv = self.anlb_map.get((bukrs, anln1, anln2, CON_AFABE1))
        if anlb_srv:
            row.afasl01 = anlb_srv.get('AFASL', '')
            row.ndjar01 = _to_int(anlb_srv.get('NDJAR'))
            row.ndper01 = _to_int(anlb_srv.get('NDPER'))
        
        anlb_pcv = self.anlb_map.get((bukrs, anln1, anln2, CON_AFABE2))
        if anlb_pcv:
            row.afasl02 = anlb_pcv.get('AFASL', '')
            row.ndjar02 = _to_int(anlb_pcv.get('NDJAR'))
            row.ndper02 = _to_int(anlb_pcv.get('NDPER'))
        
        return row


# =============================================================================
# Main Report class - fetch_data MIGRATED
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
        p = self.params
        
        # Build asset class filter based on enabled divisions
        anlkl_filter: list[str] = []
        if p.incl_fixed:
            anlkl_filter.extend(CON_FIXED)
        if p.incl_leased:
            anlkl_filter.extend(CON_LEASED)
        if p.incl_die:
            anlkl_filter.extend(CON_DIE)
        anlkl_set = set(anlkl_filter)
        
        with SAPClient() as sap:
            # 1. Company info
            self._company_info = CompanyInfoService.get(sap, p.bukrs)
            self.context.metadata['company'] = self._company_info
            
            # 2. T093B - currency per dep area (service tra ve dict {AFABE: WAERS})
            t093b_map = AssetMasterService.get_currencies(
                sap, bukrs=p.bukrs,
                afabe_list=[CON_AFABE1, CON_AFABE2],
            )
            waers_srv = t093b_map.get(CON_AFABE1, '')
            waers_pcv = t093b_map.get(CON_AFABE2, '')
            
            # 3. TABWT - transaction type texts (service tra ve dict {BWASL: BTXT})
            tabwt_map = AssetTransactionService.get_transaction_types(sap, spras='E')
            
            # 4. ANLAV - asset master records.
            # ANLAV view not accessible via RFC in V010 → use ANLA with probe_optional
            # cho cac fields optional (STORT, KOSTL, ORD43, INVZU, ...).
            # Filter ANLKL Python-side.
            anlav_fields = [
                'BUKRS', 'ANLN1', 'ANLN2', 'ANLKL',
                'AKTIV', 'TXT50', 'TXA50', 'INVNR', 'MENGE', 'MEINS',
                'LIFNR', 'HERST', 'XAFABCH', 'TYPBZ', 'VMGLI',
                # Optional fields (probed individually, may not exist in V010)
                'GPLAB', 'BSTDT', 'KOSTL', 'STORT', 'MSFAK', 'XSTIL',
                'ORD43', 'INVZU',
                # Leasing fields
                'LEAFI', 'LVTNR', 'LVDAT', 'LKDAT', 'LEABG', 'LEART',
                'LBASW', 'LKAUF', 'LEANZ', 'LEGEB',
            ]
            anlav_rows_all = AssetMasterService.get_assets(
                sap,
                bukrs=p.bukrs,
                fields=anlav_fields,
                probe_optional=True,
            )
            # Filter ANLKL Python-side
            if anlkl_set:
                anlav_rows = [
                    r for r in anlav_rows_all
                    if (r.get('ANLKL', '') or '').strip() in anlkl_set
                ]
            else:
                anlav_rows = anlav_rows_all
            log.info(f"ANLAV loaded: {len(anlav_rows_all)} raw, {len(anlav_rows)} after ANLKL filter")
            
            # 5. ANLV - insurance: service tu filter latest BDATU + return dict[(ANLN1,ANLN2):row]
            # ZFV0015 aggregator expects dict[(BUKRS, ANLN1, ANLN2): VSART_text]
            # → reshape 3-tuple key + extract VSART
            anlv_latest = AssetMasterService.get_insurance(sap, bukrs=p.bukrs)
            anlv_map: dict[tuple, str] = {}
            for (anln1, anln2), row in anlv_latest.items():
                vsart = (row.get('VSART', '') or '').strip()
                anlv_map[(p.bukrs, anln1, anln2)] = vsart
            log.info(f"ANLV loaded: {len(anlv_map)} insurance records (latest BDATU)")
            
            # 6. ANLB - depreciation (SRV + PCV).
            # Service tra ve dict[(ANLN1, ANLN2, AFABE): row]
            # ZFV0015 aggregator expects dict[(BUKRS, ANLN1, ANLN2, AFABE): row]
            # → prefix BUKRS to key
            anlb_3tuple = AssetMasterService.get_depreciation_terms(
                sap, bukrs=p.bukrs,
                afabe_list=[CON_AFABE1, CON_AFABE2],
            )
            anlb_map: dict[tuple, dict] = {}
            for (anln1, anln2, afabe), row in anlb_3tuple.items():
                anlb_map[(p.bukrs, anln1, anln2, afabe)] = row
            log.info(f"ANLB loaded: {len(anlb_map)} dep records")
            
            # 7. ANEK + ANEPV - only if proof list mode
            anek_rows = []
            anepv_rows = []
            bkpf_reverse: dict[str, str] = {}
            asset_fi_doc_map: dict[tuple, str] = {}
            if p.proof_mode != MODE_MASTER:
                gjahr = str(p.ryear) if p.date_mode == 'period' else None
                monat = f'{p.monat:02d}' if p.date_mode == 'period' else None
                
                if not gjahr:
                    if p.date_from:
                        gjahr = str(p.date_from.year)
                        monat = f'{p.date_from.month:02d}'
                
                if gjahr:
                    # ANEK: load WITHOUT period filter (some txns have BUDAT outside period
                    # but MONAT within period)
                    anek_rows = AssetTransactionService.get_doc_headers(
                        sap, bukrs=p.bukrs, gjahr=gjahr,
                    )
                    log.info(
                        f"ANEK loaded (all year, no period filter): {len(anek_rows)} rows"
                    )
                    
                    # ANEPV - posting values per dep area
                    anepv_rows = AssetTransactionService.get_posting_values(
                        sap, bukrs=p.bukrs, gjahr=gjahr,
                        afabe_list=[CON_AFABE1, CON_AFABE2],
                    )
                    
                    # BSEG lookup heuristic - chỉ lookup cho assets có ANEP.BELNR
                    # là internal doc (need FI lookup), skip cho Fixed asset đã có
                    # ANEP.BELNR = FI doc rồi.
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
                        asset_fi_doc_map = AssetTransactionService.get_fi_doc_map(
                            sap, bukrs=p.bukrs, gjahr=gjahr, anln1_list=anln1_list,
                        )
                    
                    # BKPF reverse docs - dùng FI doc numbers từ BSEG mapping
                    fi_belnr_set = set()
                    for r in anepv_rows:
                        anln1 = (r.get('ANLN1', '') or '').strip()
                        anln2 = (r.get('ANLN2', '') or '').strip()
                        bwasl = (r.get('BWASL', '') or '').strip()
                        ap_belnr = (r.get('BELNR', '') or '').strip()
                        fi_doc = asset_fi_doc_map.get((anln1, anln2, bwasl))
                        if not fi_doc:
                            fi_doc = asset_fi_doc_map.get((anln1, anln2))
                        if not fi_doc:
                            fi_doc = ap_belnr
                        if fi_doc:
                            fi_belnr_set.add(fi_doc)
                    if fi_belnr_set:
                        bkpf_reverse = AssetTransactionService.get_reverse_docs(
                            sap, bukrs=p.bukrs, gjahr=gjahr,
                            belnr_list=sorted(fi_belnr_set),
                        )
            
            # 8. Vendor + leasing company names (LFA1 + ADRC join, service handles all)
            lifnr_set: set[str] = set()
            for r in anlav_rows:
                lf = (r.get('LIFNR', '') or '').strip()
                if lf:
                    lifnr_set.add(lf)
                lea = (r.get('LEAFI', '') or '').strip()
                if lea:
                    lifnr_set.add(lea)
            lfa1_names = AssetMasterService.get_vendor_names(sap, lifnr_list=sorted(lifnr_set))
        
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
        
        self.context.metadata['fmt_date'] = _fmt_date
        
        return data


# =============================================================================
# Excel Renderer (unchanged - no SAP calls)
# =============================================================================
class AssetProofExcelRenderer(ExcelRendererBase):
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
        
        data: AssetProofData = context.data
        
        if not data.sections or all(len(s.rows) == 0 for s in data.sections):
            ws = workbook.create_sheet(title='No Data')
            ws['A1'] = 'No data found for the selected criteria.'
            return
        
        header_font = Font(bold=True, size=10)
        header_fill = PatternFill('solid', start_color='DBE5F1')
        section_title_font = Font(bold=True, size=12, color='1F3864')
        center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
        thin = Side(style='thin', color='808080')
        border_box = Border(left=thin, right=thin, top=thin, bottom=thin)
        thick = Side(style='medium', color='1F3864')
        border_thick_bottom = Border(left=thin, right=thin, top=thin, bottom=thick)
        
        for sec_idx, section in enumerate(data.sections):
            if not section.rows:
                continue
            
            div_short = {DIV_FIXED: 'Fixed', DIV_LEASED: 'Leased', DIV_DIE: 'Die'}.get(
                section.division, section.division)
            mode_short = {MODE_MASTER: 'Master', MODE_INCREASE: 'Inc', MODE_DECREASE: 'Dec'}.get(
                section.mode, section.mode)
            sheet_name = f'{div_short}_{mode_short}'[:31]
            ws = workbook.create_sheet(title=sheet_name)
            
            ws['A1'] = section.title
            ws['A1'].font = section_title_font
            ws['A2'] = section.list_kind_text
            ws['A2'].font = Font(italic=True)
            company = context.metadata.get('company')
            bukrs_val = getattr(company, 'bukrs', '') if company else ''
            name_val = getattr(company, 'name', '') if company else ''
            ws['A3'] = f"Company: {bukrs_val} - {name_val}"
            ws['A4'] = context.metadata.get('period_text', '')
            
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
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
        
        is_proof = section.mode in (MODE_INCREASE, MODE_DECREASE)
        is_leased = section.division == DIV_LEASED
        is_die = section.division == DIV_DIE
        
        col_widths = {
            1: 16, 2: 14, 3: 14, 4: 14, 5: 16, 6: 16,
            7: 14, 8: 14, 9: 14, 10: 14, 11: 14, 12: 14,
            13: 14, 14: 14,
        }
        for c, w in col_widths.items():
            ws.column_dimensions[get_column_letter(c)].width = w
        
        cur_row = start_row
        
        if is_proof:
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
        
        headers_l3 = [
            ('Description 1', 1), ('Description 2', 1),
            ('Useful life SRV', 1), ('Useful life PCV', 1),
        ]
        self._write_header_row(ws, cur_row, headers_l3, header_font, header_fill,
                                center_align, border_box)
        cur_row += 1
        
        headers_l4 = [
            ('Cost Center', 1), ('Shift factor', 1),
            ('Asset shutdown', 1), ('Eval.grp 3', 1),
        ]
        self._write_header_row(ws, cur_row, headers_l4, header_font, header_fill,
                                center_align, border_box)
        cur_row += 1
        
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
        
        right_align = Alignment(horizontal='right', vertical='center')
        
        for asset in section.rows:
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
            
            ws.cell(row=cur_row, column=1, value=asset.txt50)
            ws.cell(row=cur_row, column=2, value=asset.txa50)
            ws.cell(row=cur_row, column=3,
                    value=f'{asset.ndjar01} / {asset.ndper01}' if asset.ndjar01 or asset.ndper01 else '')
            ws.cell(row=cur_row, column=4,
                    value=f'{asset.ndjar02} / {asset.ndper02}' if asset.ndjar02 or asset.ndper02 else '')
            self._apply_borders(ws, cur_row, 1, 4, border_box)
            cur_row += 1
            
            ws.cell(row=cur_row, column=1, value=asset.kostl)
            ws.cell(row=cur_row, column=2, value=asset.msfak)
            ws.cell(row=cur_row, column=3, value=asset.xstil)
            ws.cell(row=cur_row, column=4, value=asset.ord43)
            self._apply_borders(ws, cur_row, 1, 4, border_box)
            cur_row += 1
            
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
            
            for c in range(1, 15):
                cell = ws.cell(row=cur_row - 1, column=c)
                if cell.border:
                    cell.border = border_thick_bottom
        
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
