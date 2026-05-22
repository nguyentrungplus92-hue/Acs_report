#!/usr/bin/env python
"""
DEEP DEBUG - test multiple assets to find which ones STILL have diff vs SAP.
Place in C:\Project\Acs_report and run.
"""

import os
import sys
sys.path.insert(0, os.path.abspath("."))

for sm in ["Acs_report.settings", "acs_report.settings", "config.settings"]:
    try:
        os.environ.setdefault("DJANGO_SETTINGS_MODULE", sm)
        import django
        django.setup()
        break
    except Exception:
        if "DJANGO_SETTINGS_MODULE" in os.environ:
            del os.environ["DJANGO_SETTINGS_MODULE"]

print("=" * 80)
print("TEST MULTIPLE ASSETS - find which ones still differ from SAP")
print("=" * 80)

from reports.zfv0007 import AssetAggregator, AssetParams
from reports.sap_client import SAPClient
from decimal import Decimal

params = AssetParams(
    bukrs="V010", gjahr="2026", month="3",
    afab_srv="01", afab_pcv="30",
    print_date_stamp=False,
)

print("Loading data...")
with SAPClient() as sap:
    aggregator = AssetAggregator(params, sap)
    report_data = aggregator.execute()
print(f"Loaded {len(report_data.rows)} rows")
print()

# SAP expected values (Z column for SRV)
sap_expected = {
    ("001002000326", "0000"): Decimal("-454.17"),
    ("001002000337", "0000"): Decimal("-1042.79"),
    ("001002000338", "0000"): Decimal("-1606.79"),
    ("001002000339", "0000"): Decimal("-468.50"),
    ("001002000343", "0000"): Decimal("-309.84"),
    ("001003013460", "0001"): Decimal("-23.41"),
    ("001003013479", "0000"): Decimal("-5.60"),
    ("001003013494", "0000"): Decimal("-5.51"),
    ("001003013504", "0000"): Decimal("-26.83"),
    ("001003013511", "0000"): Decimal("-76.64"),
    ("001003013533", "0000"): Decimal("-175.60"),
    ("001003013534", "0000"): Decimal("-197.53"),
    ("001003013550", "0000"): Decimal("-1154.38"),
    ("001003013588", "0000"): Decimal("-373.78"),
}

# Build lookup
web_data = {}
for row in report_data.rows:
    web_data[(row.anln1, row.anln2)] = row

# Compare
print(f"{'Asset':<22} {'WEB Z':>12} {'SAP Z':>12} {'Diff':>8} {'Status':<10} {'Acq':>12} {'Life':<8} {'KNAFA':>12}")
print("=" * 110)

still_diff = []
matched = []
for key, sap_z in sap_expected.items():
    row = web_data.get(key)
    if not row:
        print(f"{key[0]+'/'+key[1]:<22} NOT FOUND")
        continue
    web_z = row.srv_dep
    diff = web_z - sap_z
    knafa = row.srv_bchwrt - row.z_val  # = book_FY_start - acq = KNAFA (negative)
    if abs(diff) < Decimal("0.005"):
        status = "MATCH"
        matched.append(key)
    else:
        status = "DIFF " + ("+" if diff > 0 else "-")
        still_diff.append((key, row, sap_z, web_z, diff))
    print(f"{key[0]+'/'+key[1]:<22} {web_z:>12} {sap_z:>12} {diff:>8} {status:<10} {row.z_val:>12} {row.srv_ndjar+'/'+row.srv_ndper:<8} {knafa:>12}")

print()
print(f"Matched: {len(matched)} / {len(sap_expected)}")
print(f"Still differ: {len(still_diff)}")

# For the ones still differing, show details
if still_diff:
    print()
    print("DETAILS FOR ASSETS STILL DIFFERING:")
    print("=" * 80)
    for key, row, sap_z, web_z, diff in still_diff:
        print(f"\nAsset {key[0]}/{key[1]}:")
        print(f"  aktiv (cap date): {row.aktiv}")
        print(f"  acq (z_val): {row.z_val}")
        print(f"  srv_ndjar/ndper: {row.srv_ndjar}/{row.srv_ndper}")
        print(f"  Book FY start (X): {row.srv_bchwrt}")
        print(f"  KNAFA = book - acq = {row.srv_bchwrt - row.z_val}")
        print(f"  Web srv_dep: {row.srv_dep}")
        print(f"  SAP expects:  {sap_z}")
        print(f"  DIFF: {diff}")
        # Try multiple formulas
        from decimal import ROUND_HALF_UP, ROUND_HALF_DOWN
        try:
            life = int(row.srv_ndjar) * 12 + (int(row.srv_ndper) if row.srv_ndper.strip() else 0)
            if life > 0:
                # Method A: round monthly first HALF_UP, × 3
                monthly_r = (row.z_val / Decimal(life)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                a = -monthly_r * 3
                # Method B: precise × 3, round HALF_UP
                b = -(row.z_val * 3 / Decimal(life)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                # Method C: precise × 3, round HALF_DOWN
                c = -(row.z_val * 3 / Decimal(life)).quantize(Decimal("0.01"), rounding=ROUND_HALF_DOWN)
                # Method D: round monthly HALF_DOWN, × 3
                monthly_d = (row.z_val / Decimal(life)).quantize(Decimal("0.01"), rounding=ROUND_HALF_DOWN)
                d = -monthly_d * 3
                print(f"  Method A (round monthly HALF_UP × 3): {a}")
                print(f"  Method B (precise × 3 HALF_UP): {b}")
                print(f"  Method C (precise × 3 HALF_DOWN): {c}")
                print(f"  Method D (round monthly HALF_DOWN × 3): {d}")
                
                # Which matches SAP?
                for label, val in [("A", a), ("B", b), ("C", c), ("D", d)]:
                    if val == sap_z:
                        print(f"  ✓ Method {label} matches SAP!")
        except Exception as e:
            print(f"  Error computing methods: {e}")
