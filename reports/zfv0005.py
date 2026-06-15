"""
=============================================================================
  ZFV0005 - Bankroll Status Daily Report
=============================================================================

Port từ ABAP ZRFV0005.

Mục đích: Hiển thị trạng thái dòng tiền tại 1 ngày cụ thể (KEY DATE) - các
tài khoản tiền mặt (Cash), tiền gửi (Cash in Bank/Deposits), tiền gửi có kỳ
hạn (Time deposits), và các khoản vay ngắn/dài hạn (Short-Term Borrowings).

Data flow:
1. GLT0 → Số dư đầu THÁNG (TSLVT/HSLVT lũy kế đến tháng trước)
2. BSIS → Transactions trong khoảng [đầu tháng .. KEY_DATE]
   - BUDAT < KEY_DATE → cộng vào TSLVT/HSLVT (update balance brought fwd)
   - BUDAT == KEY_DATE → cộng vào SWRBT/HWRBT (today's movements)
3. ETSLV/EHSLV = end balance = TSLVT + SWRBT - HWRBT

Groups (sections):
- Cash (1111*, 1112*, 1113*)
- Cash in Bank (1121*, 1122*, 1123* - exclude special accounts)
- Time deposits (rest of deposit-like accounts)
- Bank total
- Total
- Short-Term Borrowings (3110*, 3410*) - separate section after Total
=============================================================================
"""
from __future__ import annotations

import logging
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import Decimal
from typing import Any

from django import forms
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from reports.core import (
    BaseReport, ReportContext,
    CompanyInfoService, ExcelRendererBase,
    SAPReportError, ValidationError,
    SAPClient,
    GLT0Service, BSISService, SKB1Service,
)


log = logging.getLogger(__name__)


# =============================================================================
# CONSTANTS
# =============================================================================

DEFAULT_KTOPL = 'PCV'
DEFAULT_RLDNR = '00'
DEFAULT_RRCTY = '0'
DEFAULT_RVERS = '001'
DEFAULT_WAERS = 'USD'

# G/L Account patterns cho cac groups (theo ABAP ZRFV0005 INIT_PARAMS)
CASH_PATTERNS = [
    ('1111', 'CP'),  # Cash on hand
    ('1112', 'CP'),
    ('1113', 'CP'),
]

DEPOSIT_PATTERNS = [
    ('1121', 'CP'),  # Cash in Bank / Deposits (Ordinary - VND/USD bank accounts)
    ('1122', 'CP'),
    ('1123', 'CP'),
]

# Time deposit accounts (riêng group cho VND/USD time deposits)
TIME_DEPOSIT_PATTERNS = [
    ('1281', 'CP'),  # Time deposits (<=3M, >3M, FX...)
]

# Accounts excluded khoi DEPOSIT (di vao Time deposits group)
DEPOSIT_EXCLUSIONS = ['1122001000', '1122101000']

# Short-Term + Long-Term Borrowings patterns (cho BSIS query thu 2)
BORR2_PATTERNS = [
    ('3110', 'CP'),  # Short-term borrowings
    ('3410', 'CP'),  # Long-term borrowings
]

# Loans accounts (specific - cho BSIS link query)
BORRO_ACCOUNTS = [
    '3110000000',  # SHORT-TERM BORROWING
    '3110500000',  # SHORT-TERM LOANS PAYABLE
    '3410000000',  # LONG-TERM BORROWINGS
    '3410500000',  # LONG-TERM BORROWINGS (alt)
]

# Currencies KHONG co decimal (giong ZFV0004)
ZERO_DECIMAL_CURRENCIES = {'VND', 'JPY'}

# Group section labels (match SAP output)
GROUP_CASH = 'Cash on hand'
GROUP_DEPOSIT = 'Ordinary account'                # SAP: "Ordinary account total"
GROUP_TIME_DEPOSIT = 'Time deposit'               # SAP: "Time deposit total"
GROUP_BANK_TOTAL = 'Bank deposits'                # SAP: "Bank deposits total"
GROUP_TOTAL = 'Total'                              # SAP: "Total"
GROUP_BORROWING = 'Loans'                          # SAP: "** Loans:"


# =============================================================================
# DATACLASSES
# =============================================================================

@dataclass
class BankrollRow:
    """
    1 row trong report - account hoac subtotal/total.
    """
    hkont: str = ''
    txt50: str = ''
    rtcur: str = ''
    waers: str = ''
    
    tslvt: Decimal = Decimal('0')
    hslvt: Decimal = Decimal('0')
    swrbt: Decimal = Decimal('0')
    sdmbt: Decimal = Decimal('0')
    hwrbt: Decimal = Decimal('0')
    hdmbt: Decimal = Decimal('0')
    etslv: Decimal = Decimal('0')
    ehslv: Decimal = Decimal('0')
    
    is_subtotal: bool = False
    is_borrowing: bool = False
    
    def update_end_balance(self):
        """Tinh lai ETSLV/EHSLV tu cac fields khac."""
        self.etslv = self.tslvt + self.swrbt - self.hwrbt
        self.ehslv = self.hslvt + self.sdmbt - self.hdmbt


@dataclass
class BankrollData:
    """Du lieu cho report."""
    company_name: str = ''
    bukrs: str = ''
    key_date: date | None = None
    local_currency: str = ''
    print_date: str = ''
    
    cash_rows: list[BankrollRow] = field(default_factory=list)
    cash_subtotal: BankrollRow | None = None
    
    deposit_rows: list[BankrollRow] = field(default_factory=list)
    deposit_subtotal: BankrollRow | None = None
    
    time_deposit_rows: list[BankrollRow] = field(default_factory=list)
    time_deposit_subtotal: BankrollRow | None = None
    
    bank_total: BankrollRow | None = None
    total: BankrollRow | None = None
    
    borrowing_rows: list[BankrollRow] = field(default_factory=list)
    borrowing_subtotal: BankrollRow | None = None
    
    error_message: str = ''
    
    @property
    def has_data(self) -> bool:
        return bool(
            self.cash_rows or self.deposit_rows
            or self.time_deposit_rows or self.borrowing_rows
        )


@dataclass
class BankrollParams:
    """Params cua report."""
    bukrs: str
    key_date: date
    hkont_from: str = ''
    hkont_to: str = ''
    ktopl: str = DEFAULT_KTOPL
    waers: str = DEFAULT_WAERS
    rldnr: str = DEFAULT_RLDNR
    rrcty: str = DEFAULT_RRCTY
    rvers: str = DEFAULT_RVERS
    print_date_stamp: bool = False
    
    borro_patterns: list | None = None
    cash_patterns: list | None = None
    dpst_patterns: list | None = None
    time_deposit_patterns: list | None = None
    borr2_patterns: list | None = None
    hkont_patterns: list | None = None


# =============================================================================
# FORM
# =============================================================================

class BankrollParamsForm(forms.Form):
    """Selection screen cho ZFV0005."""
    
    bukrs = forms.CharField(
        label='Company Code', max_length=4, required=True,
        widget=forms.TextInput(attrs={'placeholder': 'V010'}),
    )
    key_date = forms.DateField(
        label='Key Date', required=True,
        widget=forms.DateInput(attrs={'type': 'date'}),
        help_text='Ngày báo cáo (mặc định: hôm qua)',
    )
    hkont_from = forms.CharField(
        label='G/L Account (from)', max_length=10, required=False,
        widget=forms.TextInput(attrs={'placeholder': '0000000000'}),
    )
    hkont_to = forms.CharField(
        label='G/L Account (to)', max_length=10, required=False,
        widget=forms.TextInput(attrs={'placeholder': '9999999999'}),
    )
    ktopl = forms.CharField(
        label='Chart of Accounts', max_length=4, required=True,
        initial=DEFAULT_KTOPL,
        widget=forms.TextInput(attrs={'placeholder': 'PCV'}),
    )
    waers = forms.CharField(
        label='Local Currency', max_length=5, required=True,
        initial=DEFAULT_WAERS,
        widget=forms.TextInput(attrs={'placeholder': 'USD'}),
    )
    rldnr = forms.CharField(
        label='Ledger', max_length=2, required=True, initial=DEFAULT_RLDNR,
    )
    rrcty = forms.CharField(
        label='Record Type', max_length=1, required=True, initial=DEFAULT_RRCTY,
    )
    rvers = forms.CharField(
        label='Version', max_length=3, required=True, initial=DEFAULT_RVERS,
    )
    
    borro_input = forms.CharField(
        label='LOANS (Text) - PA-BORRO',
        required=False,
        widget=forms.Textarea(attrs={
            'rows': 4, 'cols': 25,
            'style': 'font-family: Courier New, monospace; font-size: 12px;',
        }),
        help_text='Exact accounts (1 per line). Default: 4 LOANS accounts',
    )
    cash_input = forms.CharField(
        label='CASH ON HAND - PA-CASH',
        required=False,
        widget=forms.Textarea(attrs={
            'rows': 3, 'cols': 25,
            'style': 'font-family: Courier New, monospace; font-size: 12px;',
        }),
        help_text='Patterns voi * (1 per line). Default: 1111*, 1112*, 1113*',
    )
    dpst_input = forms.CharField(
        label='CASH IN BANK - PA-DPST',
        required=False,
        widget=forms.Textarea(attrs={
            'rows': 5, 'cols': 25,
            'style': 'font-family: Courier New, monospace; font-size: 12px;',
        }),
        help_text='Patterns voi * (1 per line). Default: 1121*, 1122*, 1123* (loai tru 2 accounts)',
    )
    borr2_input = forms.CharField(
        label='LOANS - PA-BORR2',
        required=False,
        widget=forms.Textarea(attrs={
            'rows': 2, 'cols': 25,
            'style': 'font-family: Courier New, monospace; font-size: 12px;',
        }),
        help_text='Patterns voi * (1 per line). Default: 3110*, 3410*',
    )
    hkont_input = forms.CharField(
        label='General Ledger Account - PA-HKONT',
        required=False,
        widget=forms.Textarea(attrs={
            'rows': 6, 'cols': 25,
            'style': 'font-family: Courier New, monospace; font-size: 12px;',
        }),
        help_text='Patterns voi * (1 per line). Default: all cash + deposit patterns',
    )
    
    print_date_stamp = forms.BooleanField(
        label='Date stamp on Report',
        required=False, initial=False,
    )
    
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        if not self.is_bound:
            self.fields['borro_input'].initial = self._format_patterns_to_text(
                [(acc, 'EQ') for acc in BORRO_ACCOUNTS]
            )
            self.fields['cash_input'].initial = self._format_patterns_to_text(
                [(p + '*', 'CP') for p, _ in CASH_PATTERNS]
            )
            dpst_lines = [(p + '*', 'CP') for p, _ in DEPOSIT_PATTERNS]
            dpst_lines.extend([('!' + acc, 'EX') for acc in DEPOSIT_EXCLUSIONS])
            self.fields['dpst_input'].initial = self._format_patterns_to_text(dpst_lines)
            self.fields['borr2_input'].initial = self._format_patterns_to_text(
                [(p + '*', 'CP') for p, _ in BORR2_PATTERNS]
            )
            hkont_lines = []
            for p, _ in CASH_PATTERNS:
                hkont_lines.append((p + '*', 'CP'))
            for p, _ in DEPOSIT_PATTERNS:
                hkont_lines.append((p + '*', 'CP'))
            for p, _ in TIME_DEPOSIT_PATTERNS:
                hkont_lines.append((p + '*', 'CP'))
            self.fields['hkont_input'].initial = self._format_patterns_to_text(hkont_lines)
    
    @staticmethod
    def _format_patterns_to_text(patterns: list) -> str:
        return '\n'.join(p for p, _ in patterns)
    
    @staticmethod
    def _parse_text_to_patterns(text: str) -> list:
        if not text:
            return []
        
        result = []
        for line in text.splitlines():
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            
            if line.startswith('!'):
                pattern = line[1:].strip()
                if pattern.endswith('*'):
                    pattern = pattern[:-1]
                result.append((pattern, 'EX'))
                continue
            
            if line.endswith('*'):
                pattern = line[:-1].strip()
                result.append((pattern, 'CP'))
            else:
                result.append((line, 'EQ'))
        
        return result
    
    @staticmethod
    def _to_upper(value: str) -> str:
        return (value or '').strip().upper()
    
    @staticmethod
    def _pad_hkont(value: str) -> str:
        v = (value or '').strip()
        if not v:
            return ''
        return v.zfill(10)
    
    def clean_bukrs(self):
        return self._to_upper(self.cleaned_data.get('bukrs', ''))
    
    def clean_hkont_from(self):
        return self._pad_hkont(self.cleaned_data.get('hkont_from', ''))
    
    def clean_hkont_to(self):
        return self._pad_hkont(self.cleaned_data.get('hkont_to', ''))
    
    def clean_ktopl(self):
        return self._to_upper(self.cleaned_data.get('ktopl', ''))
    
    def clean_waers(self):
        return self._to_upper(self.cleaned_data.get('waers', ''))
    
    def clean_rldnr(self):
        return self._to_upper(self.cleaned_data.get('rldnr', ''))
    
    def clean_borro_input(self):
        return self._parse_text_to_patterns(self.cleaned_data.get('borro_input', ''))
    
    def clean_cash_input(self):
        return self._parse_text_to_patterns(self.cleaned_data.get('cash_input', ''))
    
    def clean_dpst_input(self):
        return self._parse_text_to_patterns(self.cleaned_data.get('dpst_input', ''))
    
    def clean_borr2_input(self):
        return self._parse_text_to_patterns(self.cleaned_data.get('borr2_input', ''))
    
    def clean_hkont_input(self):
        return self._parse_text_to_patterns(self.cleaned_data.get('hkont_input', ''))
    
    def clean(self):
        cleaned = super().clean()
        
        low = cleaned.get('hkont_from')
        hi = cleaned.get('hkont_to')
        if low and hi and low > hi:
            raise forms.ValidationError("G/L Account: 'from' phải <= 'to'")
        
        return cleaned


# =============================================================================
# AGGREGATOR
# =============================================================================

class BankrollAggregator:
    """
    Service load + aggregate data tu GLT0 + BSIS.
    """
    
    def __init__(self, params: BankrollParams, local_currency: str):
        self.params = params
        self.local_currency = local_currency
        
        self.rows_by_account: dict[str, BankrollRow] = {}
        self.account_currencies: dict[str, str] = {}
        self.account_texts: dict[str, str] = {}
        self.borrowing_rows_by_account: dict[str, BankrollRow] = {}
        
        self.cash_patterns = self._resolve_patterns(
            params.cash_patterns,
            default=[(p, 'CP') for p, _ in CASH_PATTERNS],
        )
        self.dpst_patterns = self._resolve_patterns(
            params.dpst_patterns,
            default=[(p, 'CP') for p, _ in DEPOSIT_PATTERNS],
        )
        self.time_deposit_patterns = self._resolve_patterns(
            params.time_deposit_patterns,
            default=[(p, 'CP') for p, _ in TIME_DEPOSIT_PATTERNS],
        )
        self.borr2_patterns = self._resolve_patterns(
            params.borr2_patterns,
            default=[(p, 'CP') for p, _ in BORR2_PATTERNS],
        )
        self.hkont_patterns = self._resolve_patterns(
            params.hkont_patterns,
            default=([(p, 'CP') for p, _ in CASH_PATTERNS]
                     + [(p, 'CP') for p, _ in DEPOSIT_PATTERNS]
                     + [(p, 'CP') for p, _ in TIME_DEPOSIT_PATTERNS]),
        )
        self.borro_patterns = self._resolve_patterns(
            params.borro_patterns,
            default=[(acc, 'EQ') for acc in BORRO_ACCOUNTS],
        )
        
        self.deposit_exclusions = [
            p for p, mode in self.dpst_patterns if mode == 'EX'
        ]
        self.dpst_patterns = [
            (p, mode) for p, mode in self.dpst_patterns if mode != 'EX'
        ]
    
    @staticmethod
    def _resolve_patterns(user_patterns: list | None, default: list) -> list:
        if user_patterns:
            return list(user_patterns)
        return list(default)
    
    def load(self, sap_client):
        """Load all data: GLT0 + BSIS + SKAT + SKB1."""
        from reports.core import JapaneseFiscalCalendar
        fp = JapaneseFiscalCalendar.to_fiscal_period(
            self.params.key_date.year, self.params.key_date.month
        )
        fiscal_year = fp.fiscal_year
        period = fp.fiscal_period
        
        month_begin = date(
            self.params.key_date.year,
            self.params.key_date.month,
            1
        )
        
        log.info(
            f"[ZFV0005] Loading data: bukrs={self.params.bukrs} "
            f"key_date={self.params.key_date} "
            f"month_begin={month_begin} "
            f"fiscal_year={fiscal_year} period={period}"
        )
        
        self._load_glt0_month_begin(sap_client, fiscal_year, period)
        self._load_bsis_transactions(sap_client, month_begin)
        
        all_accounts = list(self.rows_by_account.keys()) + list(self.borrowing_rows_by_account.keys())
        if all_accounts:
            self._load_skat_texts(sap_client, all_accounts)
        
        for row in self.rows_by_account.values():
            row.txt50 = self.account_texts.get(row.hkont, '')
            row.update_end_balance()
        
        for row in self.borrowing_rows_by_account.values():
            row.txt50 = self.account_texts.get(row.hkont, '')
            row.update_end_balance()
        
        self._remove_zero_rows()
    
    def _load_glt0_month_begin(self, sap_client, fiscal_year: int, period: int):
        """
        Load GLT0 → tinh TSLVT/HSLVT = HSLVT + sum(HSL01..HSL[period-1]).
        """
        rows = GLT0Service.get_rows(
            sap_client=sap_client,
            bukrs=self.params.bukrs,
            fiscal_year=fiscal_year,
            rldnr=self.params.rldnr,
            rrcty=self.params.rrcty,
            rvers=self.params.rvers,
        )
        
        all_hkont_patterns = (
            self.cash_patterns + self.dpst_patterns + self.time_deposit_patterns
        )
        
        for row in rows:
            account = row.get('RACCT', '').strip()
            if not account:
                continue
            
            if not self._matches_any_pattern(account, all_hkont_patterns):
                continue
            
            if not self._in_hkont_range(account):
                continue
            
            tslvt_carry = row.get('TSLVT', Decimal('0'))
            hslvt_carry = row.get('HSLVT', Decimal('0'))
            
            t_sum = Decimal('0')
            h_sum = Decimal('0')
            for p in range(1, period):
                t_val = row.get(f'TSL{p:02d}', Decimal('0'))
                h_val = row.get(f'HSL{p:02d}', Decimal('0'))
                t_sum += t_val
                h_sum += h_val
            
            tslvt = tslvt_carry + t_sum
            hslvt = hslvt_carry + h_sum
            
            rtcur = row.get('RTCUR', '').strip()
            if rtcur in ZERO_DECIMAL_CURRENCIES:
                tslvt = tslvt * 100
            
            existing = self.rows_by_account.get(account)
            if existing is None:
                existing = BankrollRow(
                    hkont=account,
                    rtcur=rtcur,
                    waers=self.local_currency,
                )
                self.rows_by_account[account] = existing
            
            existing.tslvt += tslvt
            existing.hslvt += hslvt
    
    def _load_bsis_transactions(self, sap_client, month_begin: date):
        """
        Load BSIS rows trong khoang [month_begin..key_date].
        """
        budat_from = month_begin.strftime('%Y%m%d')
        budat_to = self.params.key_date.strftime('%Y%m%d')
        key_date_str = budat_to
        
        all_main_patterns = (
            self.cash_patterns + self.dpst_patterns + self.time_deposit_patterns
        )
        bsis_main = BSISService.get_open_items(
            sap_client=sap_client,
            bukrs_list=[self.params.bukrs],
            hkont_patterns=all_main_patterns,
            budat_from=budat_from,
            budat_to=budat_to,
        )
        
        bsis_main = [r for r in bsis_main if self._in_hkont_range(r.get('HKONT', ''))]
        
        main_accounts = list(set(r.get('HKONT', '').strip() for r in bsis_main if r.get('HKONT')))
        if main_accounts:
            self.account_currencies.update(
                SKB1Service.get_account_currencies(
                    sap_client, self.params.bukrs, main_accounts
                )
            )
        
        for r in bsis_main:
            self._apply_bsis_row(r, key_date_str, is_borrowing=False)
        
        bsis_borrowing = BSISService.get_open_items(
            sap_client=sap_client,
            bukrs_list=[self.params.bukrs],
            hkont_patterns=self.borr2_patterns,
            budat_to=budat_to,
        )
        
        bsis_borrowing = [r for r in bsis_borrowing if self._in_hkont_range(r.get('HKONT', ''))]
        
        borrowing_accounts = list(set(r.get('HKONT', '').strip() for r in bsis_borrowing if r.get('HKONT')))
        if borrowing_accounts:
            self.account_currencies.update(
                SKB1Service.get_account_currencies(
                    sap_client, self.params.bukrs, borrowing_accounts
                )
            )
        
        for r in bsis_borrowing:
            self._apply_bsis_row(r, key_date_str, is_borrowing=True)
    
    def _apply_bsis_row(self, r: dict, key_date_str: str, is_borrowing: bool):
        """Apply 1 BSIS row vao bucket phu hop."""
        hkont = r.get('HKONT', '').strip()
        if not hkont:
            return
        
        budat = r.get('BUDAT', '').strip()
        shkzg = r.get('SHKZG', '').strip()
        xnegp = r.get('XNEGP', '').strip()
        wrbtr = r.get('WRBTR', Decimal('0'))
        dmbtr = r.get('DMBTR', Decimal('0'))
        waers_doc = r.get('WAERS', '').strip()
        
        if xnegp == 'X':
            shkzg = 'H' if shkzg == 'S' else 'S'
            wrbtr = -wrbtr
            dmbtr = -dmbtr
        
        if waers_doc in ZERO_DECIMAL_CURRENCIES:
            wrbtr = wrbtr * 100
        
        acct_currency = self.account_currencies.get(hkont, waers_doc)
        
        if acct_currency == self.local_currency and waers_doc != self.local_currency:
            wrbtr = dmbtr
        
        target_dict = self.borrowing_rows_by_account if is_borrowing else self.rows_by_account
        existing = target_dict.get(hkont)
        if existing is None:
            existing = BankrollRow(
                hkont=hkont,
                rtcur=acct_currency,
                waers=self.local_currency,
                is_borrowing=is_borrowing,
            )
            target_dict[hkont] = existing
        
        is_today = (budat == key_date_str)
        
        if shkzg == 'S':
            if is_today:
                existing.swrbt += wrbtr
                existing.sdmbt += dmbtr
            else:
                existing.tslvt += wrbtr
                existing.hslvt += dmbtr
        else:
            if is_today:
                existing.hwrbt += wrbtr
                existing.hdmbt += dmbtr
            else:
                existing.tslvt -= wrbtr
                existing.hslvt -= dmbtr
    
    def _load_skat_texts(self, sap_client, accounts: list[str]):
        """Load TXT50 tu SKAT cho list accounts."""
        from reports.core import SKATService
        
        self.account_texts = SKATService.get_account_texts(
            sap_client=sap_client,
            ktopl=self.params.ktopl,
            accounts=accounts,
            spras='E',
        )
    
    @staticmethod
    def _matches_any_pattern(account: str, patterns: list[tuple[str, str]]) -> bool:
        for prefix, mode in patterns:
            if mode == 'CP':
                if account.startswith(prefix):
                    return True
            elif mode == 'EQ':
                if account == prefix:
                    return True
        return False
    
    def _in_hkont_range(self, account: str) -> bool:
        account = (account or '').strip()
        if not account:
            return False
        
        low = self.params.hkont_from
        hi = self.params.hkont_to
        
        if not low and not hi:
            return True
        if low and hi:
            return low <= account <= hi
        if low:
            return account >= low
        if hi:
            return account <= hi
        return True
    
    def _remove_zero_rows(self):
        def is_zero(row: BankrollRow) -> bool:
            return (row.tslvt == 0 and row.hslvt == 0
                    and row.swrbt == 0 and row.sdmbt == 0
                    and row.hwrbt == 0 and row.hdmbt == 0)
        
        self.rows_by_account = {
            k: v for k, v in self.rows_by_account.items() if not is_zero(v)
        }
        self.borrowing_rows_by_account = {
            k: v for k, v in self.borrowing_rows_by_account.items() if not is_zero(v)
        }
    
    def build_sections(self) -> dict:
        cash_rows = []
        deposit_rows = []
        time_deposit_rows = []
        
        for account in sorted(self.rows_by_account.keys()):
            row = self.rows_by_account[account]
            
            if self._matches_any_pattern(account, self.cash_patterns):
                cash_rows.append(row)
            elif (self._matches_any_pattern(account, self.dpst_patterns)
                  and account not in self.deposit_exclusions):
                deposit_rows.append(row)
            elif (self._matches_any_pattern(account, self.time_deposit_patterns)
                  or account in self.deposit_exclusions):
                time_deposit_rows.append(row)
            else:
                time_deposit_rows.append(row)
        
        cash_subtotal = self._make_subtotal(cash_rows, GROUP_CASH) if cash_rows else None
        deposit_subtotal = self._make_subtotal(deposit_rows, GROUP_DEPOSIT) if deposit_rows else None
        time_deposit_subtotal = self._make_subtotal(
            time_deposit_rows, GROUP_TIME_DEPOSIT
        ) if time_deposit_rows else None
        
        bank_total_inputs = deposit_rows + time_deposit_rows
        bank_total = self._make_subtotal(bank_total_inputs, GROUP_BANK_TOTAL) if bank_total_inputs else None
        
        total_inputs = cash_rows + deposit_rows + time_deposit_rows
        total = self._make_subtotal(total_inputs, GROUP_TOTAL) if total_inputs else None
        
        borrowing_rows = [
            self.borrowing_rows_by_account[acc]
            for acc in sorted(self.borrowing_rows_by_account.keys())
        ]
        borrowing_subtotal = self._make_subtotal(
            borrowing_rows, GROUP_BORROWING
        ) if borrowing_rows else None
        
        return {
            'cash_rows': cash_rows,
            'cash_subtotal': cash_subtotal,
            'deposit_rows': deposit_rows,
            'deposit_subtotal': deposit_subtotal,
            'time_deposit_rows': time_deposit_rows,
            'time_deposit_subtotal': time_deposit_subtotal,
            'bank_total': bank_total,
            'total': total,
            'borrowing_rows': borrowing_rows,
            'borrowing_subtotal': borrowing_subtotal,
        }
    
    def _make_subtotal(self, rows: list[BankrollRow], label: str) -> BankrollRow:
        subtotal = BankrollRow(
            hkont='',
            txt50=label,
            rtcur='',
            waers=self.local_currency,
            is_subtotal=True,
        )
        for r in rows:
            subtotal.hslvt += r.hslvt
            subtotal.sdmbt += r.sdmbt
            subtotal.hdmbt += r.hdmbt
            subtotal.ehslv += r.ehslv
        return subtotal


# =============================================================================
# BASE REPORT
# =============================================================================

class ZFV0005Report(BaseReport):
    """Bankroll Status Daily Report."""
    
    name = 'Bankroll Status Daily Report'
    program_id = 'ZFV005'
    
    def validate(self) -> None:
        if not self.params.bukrs:
            raise ValidationError('bukrs', 'Company Code không được để trống')
        
        if not self.params.key_date:
            raise ValidationError('key_date', 'Key Date không được để trống')
        
        if self.params.key_date > date.today():
            raise ValidationError('key_date', 'Key Date không thể trong tương lai')
        
        if not self.params.ktopl:
            raise ValidationError('ktopl', 'Chart of Accounts không được để trống')
    
    def fetch_data(self) -> dict:
        with SAPClient() as sap:
            company = CompanyInfoService.get(sap, self.params.bukrs)
            
            aggregator = BankrollAggregator(
                params=self.params,
                local_currency=company.waers,
            )
            aggregator.load(sap)
            
            sections = aggregator.build_sections()
            
            return {
                'company_name': company.name,
                'local_currency': company.waers,
                'sections': sections,
            }
    
    def process_data(self, raw_data: dict) -> BankrollData:
        from django.utils import timezone
        
        sections = raw_data['sections']
        
        data = BankrollData(
            company_name=raw_data['company_name'],
            bukrs=self.params.bukrs,
            key_date=self.params.key_date,
            local_currency=raw_data['local_currency'],
            cash_rows=sections['cash_rows'],
            cash_subtotal=sections['cash_subtotal'],
            deposit_rows=sections['deposit_rows'],
            deposit_subtotal=sections['deposit_subtotal'],
            time_deposit_rows=sections['time_deposit_rows'],
            time_deposit_subtotal=sections['time_deposit_subtotal'],
            bank_total=sections['bank_total'],
            total=sections['total'],
            borrowing_rows=sections['borrowing_rows'],
            borrowing_subtotal=sections['borrowing_subtotal'],
        )
        
        if not data.has_data:
            data.error_message = (
                f"Không có dữ liệu cho ngày {self.params.key_date.strftime('%d/%m/%Y')} "
                f"tại company {self.params.bukrs}"
            )
        
        if self.params.print_date_stamp:
            data.print_date = timezone.localtime().strftime('%d/%m/%Y %H:%M:%S')
        
        return data


# =============================================================================
# EXCEL RENDERER
# =============================================================================

class BankrollExcelRenderer(ExcelRendererBase):
    """Excel renderer cho Bankroll Status."""
    
    def write_workbook(self, workbook, context: ReportContext) -> None:
        data: BankrollData = context.data
        params: BankrollParams = context.params
        
        ws = workbook.create_sheet(title='Bankroll Status')
        
        header_fill = PatternFill(start_color='B8CCE4', end_color='B8CCE4', fill_type='solid')
        header_font = Font(name='Arial', size=10, bold=True, color='1F3864')
        subtotal_fill = PatternFill(start_color='F5F8FC', end_color='F5F8FC', fill_type='solid')
        subtotal_font = Font(name='Arial', size=10, bold=True)
        normal_font = Font(name='Courier New', size=9)
        thin = Side(border_style='thin', color='A0A0A0')
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        right_align = Alignment(horizontal='right', vertical='center')
        left_align = Alignment(horizontal='left', vertical='center')
        center_align = Alignment(horizontal='center', vertical='center')
        
        row_idx = 1
        
        ws.cell(row=row_idx, column=1,
                value=f"{data.company_name} - Bankroll Status Daily Report").font = Font(size=12, bold=True)
        row_idx += 1
        ws.cell(row=row_idx, column=1,
                value=f"Key Date: {data.key_date.strftime('%d/%m/%Y')}").font = Font(size=10)
        row_idx += 2
        
        headers_row1 = [
            'Acct.code', 'Account name', 'Cur.',
            'Balance Brought Forward', '',
            'Receive', '',
            'Payment', '',
            'End Balance', '',
            'Confirm',
        ]
        headers_row2 = [
            '', '', '',
            f'TC', f'LC ({data.local_currency})',
            f'TC', f'LC ({data.local_currency})',
            f'TC', f'LC ({data.local_currency})',
            f'TC', f'LC ({data.local_currency})',
            '',
        ]
        
        for col_idx, val in enumerate(headers_row1, start=1):
            c = ws.cell(row=row_idx, column=col_idx, value=val)
            c.fill = header_fill
            c.font = header_font
            c.alignment = center_align
            c.border = border
        
        ws.merge_cells(start_row=row_idx, start_column=4, end_row=row_idx, end_column=5)
        ws.merge_cells(start_row=row_idx, start_column=6, end_row=row_idx, end_column=7)
        ws.merge_cells(start_row=row_idx, start_column=8, end_row=row_idx, end_column=9)
        ws.merge_cells(start_row=row_idx, start_column=10, end_row=row_idx, end_column=11)
        
        row_idx += 1
        for col_idx, val in enumerate(headers_row2, start=1):
            c = ws.cell(row=row_idx, column=col_idx, value=val)
            c.fill = header_fill
            c.font = header_font
            c.alignment = center_align
            c.border = border
        row_idx += 1
        
        def write_row(row: BankrollRow, is_subtotal=False):
            nonlocal row_idx
            fill = subtotal_fill if is_subtotal else None
            font_style = subtotal_font if is_subtotal else normal_font
            
            values = [
                row.hkont,
                row.txt50,
                row.rtcur,
                float(row.tslvt) if row.tslvt else None,
                float(row.hslvt) if row.hslvt else None,
                float(row.swrbt) if row.swrbt else None,
                float(row.sdmbt) if row.sdmbt else None,
                float(row.hwrbt) if row.hwrbt else None,
                float(row.hdmbt) if row.hdmbt else None,
                float(row.etslv) if row.etslv else None,
                float(row.ehslv) if row.ehslv else None,
                '',
            ]
            
            for col_idx, val in enumerate(values, start=1):
                c = ws.cell(row=row_idx, column=col_idx, value=val)
                c.font = font_style
                c.border = border
                if fill:
                    c.fill = fill
                if col_idx in (1, 3):
                    c.alignment = left_align
                elif col_idx == 2:
                    c.alignment = left_align
                elif col_idx >= 4 and col_idx <= 11:
                    c.alignment = right_align
                    if isinstance(val, float):
                        c.number_format = '#,##0.00;-#,##0.00'
            
            row_idx += 1
        
        def write_section(rows, subtotal):
            for r in rows:
                write_row(r, is_subtotal=False)
            if subtotal:
                write_row(subtotal, is_subtotal=True)
        
        write_section(data.cash_rows, data.cash_subtotal)
        write_section(data.deposit_rows, data.deposit_subtotal)
        write_section(data.time_deposit_rows, data.time_deposit_subtotal)
        if data.bank_total:
            write_row(data.bank_total, is_subtotal=True)
        if data.total:
            write_row(data.total, is_subtotal=True)
        
        if data.borrowing_rows:
            row_idx += 1
            ws.cell(row=row_idx, column=1, value=GROUP_BORROWING).font = Font(bold=True, size=10)
            row_idx += 1
            write_section(data.borrowing_rows, data.borrowing_subtotal)
        
        widths = [12, 40, 6, 16, 16, 16, 16, 16, 16, 16, 16, 12]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
