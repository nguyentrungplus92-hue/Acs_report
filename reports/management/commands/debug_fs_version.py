"""
Management command: debug_fs_version

Dump cấu trúc cây FS Version + sample rows của FAGL_011QT để debug.

Usage:
    python manage.py debug_fs_version --versn PCV1
"""
from django.core.management.base import BaseCommand


class Command(BaseCommand):
    help = 'Debug FS Version tree structure + FAGL_011QT'

    def add_arguments(self, parser):
        parser.add_argument('--versn', type=str, default='PCV1')

    def handle(self, *args, **options):
        from reports.sap_client import (
            SAPClient, WhereConditionBuilder,
            FAGL_011PC_FIELDS, FAGL_011ZC_FIELDS,
        )

        versn = options['versn']

        with SAPClient() as sap:
            # ==========================================
            # 1. Sample FAGL_011PC
            # ==========================================
            self.stdout.write('\n[1] FAGL_011PC - First 30 nodes:')
            self.stdout.write('-' * 100)
            
            builder = WhereConditionBuilder()
            where = builder.eq('VERSN', [versn])
            
            pc_rows = sap.read_table('FAGL_011PC', FAGL_011PC_FIELDS, where=where)
            self.stdout.write(f'    Total: {len(pc_rows)} nodes\n')
            
            self.stdout.write(
                f'    {"ID":>5} {"PARENT":>7} {"CHILD":>7} {"NEXTN":>7} '
                f'{"STUFE":>5} {"TYPE":<5} {"ERGSL":<10} {"SUMME":<6}'
            )
            
            for r in pc_rows[:30]:
                self.stdout.write(
                    f'    {r["ID"]:>5} {r["PARENT"]:>7} {r["CHILD"]:>7} '
                    f'{r["NEXTN"]:>7} {r["STUFE"]:>5} {r["TYPE"]:<5} '
                    f'{r["ERGSL"]:<10} {r["SUMME"]:<6}'
                )
            
            if len(pc_rows) > 30:
                self.stdout.write(f'    ... and {len(pc_rows) - 30} more nodes')
            
            # ==========================================
            # 2. Level 2 nodes
            # ==========================================
            self.stdout.write('\n[2] Nodes at STUFE=2 (top-level groups):')
            self.stdout.write('-' * 100)
            
            level2 = [r for r in pc_rows if r['STUFE'].strip() == '2']
            self.stdout.write(f'    Total: {len(level2)} level-2 nodes\n')
            
            for r in level2:
                self.stdout.write(
                    f'    ID={r["ID"]} ERGSL={r["ERGSL"]!r} '
                    f'TYPE={r["TYPE"]!r} STUFE={r["STUFE"]} '
                    f'PARENT={r["PARENT"]}'
                )
            
            # ==========================================
            # 3. STUFE distribution
            # ==========================================
            self.stdout.write('\n[3] STUFE distribution:')
            self.stdout.write('-' * 100)
            
            from collections import Counter
            stufe_counter = Counter(r['STUFE'] for r in pc_rows)
            for stufe, count in sorted(stufe_counter.items()):
                self.stdout.write(f'    STUFE={stufe!r}: {count} nodes')
            
            # ==========================================
            # 4. FAGL_011QT
            # ==========================================
            self.stdout.write('\n[4] FAGL_011QT - Test with various field names:')
            self.stdout.write('-' * 100)
            
            text_field_candidates = ['TXT45', 'ERGSLT', 'TXT50', 'TEXT', 'ERGSL_TEXT']
            
            for field in text_field_candidates:
                try:
                    fields = ['VERSN', 'ERGSL', 'SPRAS', field]
                    qt_rows = sap.read_table(
                        'FAGL_011QT', fields, where=where
                    )
                    self.stdout.write(self.style.SUCCESS(
                        f'    [OK] field={field!r}: {len(qt_rows)} rows'
                    ))
                    if qt_rows:
                        self.stdout.write(f'         Sample 10 rows:')
                        for r in qt_rows[:10]:
                            self.stdout.write(
                                f'           ERGSL={r["ERGSL"]!r:<12} '
                                f'SPRAS={r["SPRAS"]!r} '
                                f'{field}={r[field]!r}'
                            )
                        # Show ALL unique ERGSL
                        all_ergsl = sorted(set(r['ERGSL'].strip() for r in qt_rows))
                        self.stdout.write(f'\n         ALL unique ERGSL ({len(all_ergsl)}):')
                        # Print 20 per line
                        for i in range(0, len(all_ergsl), 20):
                            line = ', '.join(repr(e) for e in all_ergsl[i:i+20])
                            self.stdout.write(f'           {line}')
                        # Check overlap với FAGL_011PC
                        pc_ergsl = set(r['ERGSL'].strip() for r in pc_rows)
                        qt_ergsl = set(all_ergsl)
                        overlap = pc_ergsl & qt_ergsl
                        only_pc = pc_ergsl - qt_ergsl
                        only_qt = qt_ergsl - pc_ergsl
                        self.stdout.write(
                            f'\n         FAGL_011PC has {len(pc_ergsl)} unique ERGSL'
                        )
                        self.stdout.write(f'         FAGL_011QT has {len(qt_ergsl)} unique ERGSL')
                        self.stdout.write(f'         Overlap: {len(overlap)} ERGSL')
                        if only_pc:
                            self.stdout.write(
                                f'         Only in PC (no text): '
                                f'{sorted(only_pc)[:15]}...'
                            )
                        if only_qt:
                            self.stdout.write(
                                f'         Only in QT (no node): '
                                f'{sorted(only_qt)[:15]}...'
                            )
                    break
                except Exception as e:
                    err = str(e)[:80]
                    self.stdout.write(f'    [FAIL] field={field!r}: {err}')
            
            # ==========================================
            # 5. Sample FAGL_011ZC  
            # ==========================================
            self.stdout.write('\n[5] FAGL_011ZC - First 10 account intervals:')
            self.stdout.write('-' * 100)
            
            zc_rows = sap.read_table('FAGL_011ZC', FAGL_011ZC_FIELDS, where=where)
            self.stdout.write(f'    Total: {len(zc_rows)} intervals\n')
            for r in zc_rows[:10]:
                self.stdout.write(
                    f'    ERGSL={r["ERGSL"]!r} '
                    f'VONKT={r["VONKT"]!r} BISKT={r["BISKT"]!r} '
                    f'XSOLL={r["XSOLL"]!r} XHABN={r["XHABN"]!r}'
                )
        
        self.stdout.write('\n[Done]')
