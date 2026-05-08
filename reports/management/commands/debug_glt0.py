"""
Management command: debug_glt0

Inspect GLT0 data truc tiep tu SAP de tim nguyen nhan sai lech so lieu.

Usage:
    python manage.py debug_glt0 --bukrs V010 --year 2026 --period 4
"""
from collections import Counter, defaultdict
from decimal import Decimal
from django.core.management.base import BaseCommand


class Command(BaseCommand):
    help = 'Debug GLT0 raw data'

    def add_arguments(self, parser):
        parser.add_argument('--bukrs', type=str, default='V010')
        parser.add_argument('--year', type=int, default=2026)
        parser.add_argument('--period', type=int, default=4)

    def handle(self, *args, **options):
        from reports.sap_client import (
            SAPClient, get_glt0_data, get_company_info,
        )

        bukrs = options['bukrs']
        year = options['year']
        period = options['period']

        with SAPClient() as sap:
            # 1. Get company currency
            company = get_company_info(sap, bukrs)
            currency = company.get('waers', '') if isinstance(company, dict) else company.waers
            self.stdout.write(f'\n[1] Company {bukrs}: currency={currency!r}')

            # 2. Test get GLT0 KHONG filter currency
            self.stdout.write(f'\n[2] GLT0 KHONG filter currency:')
            self.stdout.write('-' * 80)
            rows_all = get_glt0_data(
                sap=sap, bukrs=bukrs, fiscal_year=year, currency=''
            )
            self.stdout.write(f'  Total rows: {len(rows_all)}')

            # RTCUR distribution
            rtcur_counter = Counter(r.get('RTCUR', '').strip() for r in rows_all)
            self.stdout.write(f'  RTCUR distribution:')
            for cur, cnt in sorted(rtcur_counter.items()):
                self.stdout.write(f'    {cur!r}: {cnt} rows')

            # Sum HSL01-HSL16 (theo currency)
            sums_by_cur = defaultdict(lambda: Decimal('0'))
            for r in rows_all:
                cur = r.get('RTCUR', '').strip()
                for p in range(1, 17):
                    field = f'HSL{p:02d}'
                    val = r.get(field, Decimal('0'))
                    if isinstance(val, Decimal):
                        sums_by_cur[cur] += val

            self.stdout.write(f'\n  Sum HSL01-16 theo RTCUR:')
            for cur in sorted(sums_by_cur):
                self.stdout.write(f'    {cur!r}: {sums_by_cur[cur]:>20,.2f}')

            # 3. Test get GLT0 CO filter currency
            self.stdout.write(f'\n[3] GLT0 FILTER currency={currency!r}:')
            self.stdout.write('-' * 80)
            rows_filtered = get_glt0_data(
                sap=sap, bukrs=bukrs, fiscal_year=year, currency=currency
            )
            self.stdout.write(f'  Total rows: {len(rows_filtered)}')

            # 4. Test cac filter khac
            self.stdout.write(f'\n[4] Other field distributions (filtered):')
            self.stdout.write('-' * 80)
            for field in ['RLDNR', 'RRCTY', 'RVERS', 'RPMAX', 'DRCRK']:
                vals = Counter(r.get(field, '').strip() for r in rows_filtered)
                self.stdout.write(f'  {field}: {dict(vals)}')

            # 5. Top accounts by sum balance
            self.stdout.write(f'\n[5] Top 10 accounts (filtered, period 1-{period}):')
            self.stdout.write('-' * 80)
            balance_by_acct = defaultdict(lambda: Decimal('0'))
            for r in rows_filtered:
                acct = r.get('RACCT', '').strip()
                for p in range(1, period + 1):
                    field = f'HSL{p:02d}'
                    val = r.get(field, Decimal('0'))
                    if isinstance(val, Decimal):
                        balance_by_acct[acct] += val

            sorted_accts = sorted(
                balance_by_acct.items(),
                key=lambda x: abs(x[1]),
                reverse=True,
            )[:10]
            for acct, bal in sorted_accts:
                self.stdout.write(f'  {acct}: {bal:>20,.2f}')

            # 6. Total all amounts
            total_all = sum(balance_by_acct.values())
            self.stdout.write(f'\n[6] TOTAL ALL (filtered, period 1-{period}):')
            self.stdout.write(f'  {total_all:,.2f}')
            self.stdout.write(f'  (Should match SAP total Assets + Liab+Equity = 0)')

        self.stdout.write('\n[Done]')
