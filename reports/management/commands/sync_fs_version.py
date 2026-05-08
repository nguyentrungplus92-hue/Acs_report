"""
Management command: sync_fs_version

Sync Financial Statement Version từ SAP DB về Postgres cache.

Usage:
    python manage.py sync_fs_version --versn PCV1
"""
from django.core.management.base import BaseCommand, CommandError
from django.db import transaction

from reports.models import FSVersionNode, FSVersionNodeType


class Command(BaseCommand):
    help = 'Sync Financial Statement Version từ SAP về local cache'

    def add_arguments(self, parser):
        parser.add_argument('--versn', type=str, help='FS Version code (vd: PCV1)')
        parser.add_argument('--dry-run', action='store_true',
                            help='Chỉ in ra số node sẽ sync, không ghi DB')

    def handle(self, *args, **options):
        versn = options.get('versn')
        dry_run = options.get('dry_run', False)

        if not versn:
            raise CommandError('Phải chỉ định --versn')

        self.stdout.write(f'\nSyncing FS Version: {versn}...')
        try:
            count = self._sync_one(versn, dry_run)
            self.stdout.write(self.style.SUCCESS(
                f'  {"Would sync" if dry_run else "Synced"} {count} nodes'
            ))
        except Exception as e:
            self.stdout.write(self.style.ERROR(f'  Error: {e}'))

    def _sync_one(self, versn, dry_run):
        """
        Sync 1 FS Version.
        
        TODO: Replace with actual SAP query via FI_BS_GET_BS_FORM_DATA RFC
        hoặc query trực tiếp T011T + FAGL_011_* tables.
        """
        sample_nodes = self._build_sample_pcv1_tree() if versn == 'PCV1' else []
        
        if not sample_nodes:
            self.stdout.write(self.style.WARNING(
                f'  Chưa có sample data cho {versn}. Cần implement query SAP thực tế.'
            ))
            return 0

        if dry_run:
            return len(sample_nodes)

        with transaction.atomic():
            FSVersionNode.objects.filter(versn=versn).delete()
            FSVersionNode.objects.bulk_create([
                FSVersionNode(versn=versn, **node_data)
                for node_data in sample_nodes
            ])

        return len(sample_nodes)

    def _build_sample_pcv1_tree(self):
        """Sample tree cho FS Version PCV1 (cho test)."""
        NT = FSVersionNodeType
        return [
            self._n(1,  1, NT.ROOT,             'PCV1',                      'Root'),
            # Assets
            self._n(2,  2, NT.POSITION,         '0XXX-1XXX',                 'Assets'),
            self._n(3,  3, NT.POSITION,         '1100',                      'Current Assets'),
            self._n(4,  4, NT.POSITION,         '1110',                      'Cash and Equivalents'),
            self._n(5,  5, NT.GL_ACCOUNT,       '1110000000',                'Cash on Hand'),
            self._n(6,  5, NT.GL_ACCOUNT,       '1120000000',                'Bank Account'),
            self._n(7,  4, NT.POSITION,         '1130',                      'Receivables'),
            self._n(8,  5, NT.ACCOUNT_INTERVAL, 'ACC 1130000000-1139999999', ''),
            self._n(9,  4, NT.POSITION,         '1140',                      'Inventory'),
            self._n(10, 5, NT.ACCOUNT_INTERVAL, 'ACC 1140000000-1149999999', ''),
            self._n(11, 3, NT.POSITION,         '1200',                      'Fixed Assets'),
            self._n(12, 4, NT.ACCOUNT_INTERVAL, 'ACC 1200000000-1299999999', ''),
            # Liabilities + Equity
            self._n(13, 2, NT.POSITION,         '2XXX-3XXX',                 "Liabilities and Shareholders' Equity"),
            self._n(14, 3, NT.POSITION,         '2100',                      'Current Liabilities'),
            self._n(15, 4, NT.ACCOUNT_INTERVAL, 'ACC 2100000000-2199999999', ''),
            self._n(16, 3, NT.POSITION,         '2200',                      'Long-term Liabilities'),
            self._n(17, 4, NT.ACCOUNT_INTERVAL, 'ACC 2200000000-2299999999', ''),
            self._n(18, 3, NT.POSITION,         '3100',                      'Capital'),
            self._n(19, 4, NT.ACCOUNT_INTERVAL, 'ACC 3100000000-3199999999', ''),
            self._n(20, 3, NT.POSITION,         '3200',                      'Retained Earnings'),
            self._n(21, 4, NT.ACCOUNT_INTERVAL, 'ACC 3200000000-3299999999', ''),
        ]

    @staticmethod
    def _n(node_id, tlevel, node_type, name, text):
        return {
            'node_id': node_id, 'tlevel': tlevel,
            'node_type': node_type, 'name': name, 'text': text,
        }
