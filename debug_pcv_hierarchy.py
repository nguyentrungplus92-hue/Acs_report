"""
Debug script: Pull PCV hierarchy structure tu SAP de phan tich.

Cach chay:
    cd C:\\Project\\Acs_report
    python manage.py shell < reports/debug_pcv_hierarchy.py

Hoac copy paste vao Django shell:
    python manage.py shell
    >>> exec(open('reports/debug_pcv_hierarchy.py').read())
"""

from reports.sap_client import SAPClient, load_profit_center_hierarchy
import json

KOKRS = 'V010'
SETCLASS = '0106'
SETNAME = 'PCV'

print(f"\n{'='*70}")
print(f"DEBUG: Load PCV hierarchy structure")
print(f"  KOKRS={KOKRS}, SETCLASS={SETCLASS}, SETNAME={SETNAME}")
print(f"{'='*70}\n")

with SAPClient() as sap:
    hierarchy = load_profit_center_hierarchy(
        sap=sap,
        kokrs=KOKRS,
        setname=SETNAME,
        setclass=SETCLASS,
        spras='E',
    )

print(f"\n--- ROOT ---")
print(f"  root: {hierarchy['root']}")

print(f"\n--- DESCRIPTIONS ({len(hierarchy['descriptions'])}) ---")
# Chỉ in các group liên quan PCV
for k, v in sorted(hierarchy['descriptions'].items())[:30]:
    print(f"  {k:20} -> {v}")

print(f"\n--- CHILDREN (parent -> [child sub-groups]) ---")
for parent, kids in hierarchy['children'].items():
    if kids:
        print(f"  {parent:20} -> {kids}")

print(f"\n--- LEAVES (group -> [(VALFROM, VALTO), ...]) ---")
for group, intervals in hierarchy['leaves'].items():
    if intervals:
        if len(intervals) <= 10:
            print(f"  {group:20} ({len(intervals)} intervals):")
            for vf, vt in intervals:
                if vf == vt:
                    print(f"      EQ   {vf}")
                else:
                    print(f"      BT   {vf} - {vt}")
        else:
            print(f"  {group:20} ({len(intervals)} intervals - first 5):")
            for vf, vt in intervals[:5]:
                if vf == vt:
                    print(f"      EQ   {vf}")
                else:
                    print(f"      BT   {vf} - {vt}")
            print(f"      ... ({len(intervals) - 5} more)")

# In ra cay PCV theo DFS de hieu structure
print(f"\n--- PCV DFS TREE (sub-groups recursive) ---")

def print_tree(group: str, depth: int = 0):
    indent = '  ' * depth
    desc = hierarchy['descriptions'].get(group, group)
    leaves = hierarchy['leaves'].get(group, [])
    children = hierarchy['children'].get(group, [])
    
    print(f"{indent}+ {group}  ({desc})  - {len(leaves)} intervals, {len(children)} sub-groups")
    
    # In leaves
    for vf, vt in leaves[:5]:
        op = 'EQ' if vf == vt else 'BT'
        print(f"{indent}    [{op}] {vf}" + (f" - {vt}" if vf != vt else ""))
    if len(leaves) > 5:
        print(f"{indent}    ... ({len(leaves) - 5} more intervals)")
    
    # Recurse vao children
    for child in children:
        print_tree(child, depth + 1)

print_tree('PCV')

print(f"\n{'='*70}")
print(f"DONE")
print(f"{'='*70}\n")
