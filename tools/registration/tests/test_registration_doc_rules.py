"""Config API v6.3.4 문서 기준 규칙: CHILD 부모 유형, Protocol 생략, 부모 목록 시트."""
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from make_registration import convert_run, read_parent_candidates
from registration_rules import row_fields
from sync_planner import plan_sync


def lookup(path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    w = Workbook(); s = w.active; s.title = 'Hostname_Lookup'
    s.append(['IP', 'Port', 'Application', 'Found', 'Hostname', 'Site', 'Source URL', 'Error'])
    for r in rows:
        s.append(r)
    w.save(path); w.close()


INVENTORY = [
    {'ApplicationShortName': 'HTTPS', 'ApplicationType': 'Well Known Apps'},
    {'ApplicationShortName': 'FTP', 'ApplicationType': 'Well Known Apps'},
    {'ApplicationShortName': 'MY_SBA', 'ApplicationType': 'Server-based Apps', 'ServerAddresses': '198.51.100.1/32'},
    {'ApplicationShortName': 'MY_URL', 'ApplicationType': 'URL Application'},
    {'ApplicationShortName': 'NO_TYPE'},
]


def child(parent, name='CHILD_A', ip='192.0.2.20'):
    mode, fields = row_fields(dict(Register='Y', ApplicationName=name, RegistrationType='CHILD', ParentApplication=parent, IP=ip))
    return {'name': name, 'mode': mode, 'fields': fields, 'rows': [2]}


class ChildParentTests(unittest.TestCase):
    def test_child_under_well_known_app_is_create(self):
        plan = plan_sync([child('HTTPS'), child('FTP', 'CHILD_B', '192.0.2.21')], INVENTORY)
        self.assertEqual([p['action'] for p in plan], ['CREATE', 'CREATE'])

    def test_child_under_sba_or_url_is_conflict(self):
        plan = plan_sync([child('MY_SBA'), child('MY_URL', 'CHILD_B', '192.0.2.21')], INVENTORY)
        self.assertEqual([p['action'] for p in plan], ['CONFLICT', 'CONFLICT'])
        self.assertIn('must be a Well Known App', plan[0]['message'])
        self.assertIn('Server-based Apps', plan[0]['message'])

    def test_unknown_parent_type_is_not_blocked(self):
        self.assertEqual(plan_sync([child('NO_TYPE')], INVENTORY)[0]['action'], 'CREATE')


class ProtocolOptionalTests(unittest.TestCase):
    def base(self, **row):
        values = dict(Register='Y', ApplicationName='APP', RegistrationType='SBA', ParentApplication='UDP', IP='192.0.2.1', Port='53')
        values.update(row)
        return row_fields(values)

    def test_empty_protocol_uses_parent(self):
        mode, fields = self.base()
        self.assertEqual((mode, fields['ParentApplication']), ('SBA', 'UDP'))
        self.assertNotIn('Protocol', fields)

    def test_matching_protocol_ok_and_mismatch_rejected(self):
        self.base(Protocol='udp')
        with self.assertRaisesRegex(ValueError, 'does not match ParentApplication'):
            self.base(Protocol='TCP')

    def test_sba_parent_must_be_transport(self):
        with self.assertRaisesRegex(ValueError, 'TCP, UDP or SCTP, got HTTP .*use RegistrationType CHILD'):
            self.base(ParentApplication='HTTP')


class ParentSheetTests(unittest.TestCase):
    def write_inventory(self, path):
        w = Workbook(); s = w.active; s.title = 'Application_List'
        s.append(['ApplicationShortName', 'ApplicationTypeCode', 'ApplicationType'])
        for row in [('FTP', 'FTP', 'Well Known Apps'), ('TCP', 'TCP', 'Well Known Apps'), ('HTTPS', 'HTTPS', 'Well Known Apps'),
                    ('MY_SBA', 'MY_SBA', 'Server-based Apps'), ('DNS', 'DNS', 'Well Known Apps')]:
            s.append(row)
        w.save(path); w.close()

    def test_parent_sheet_from_run_inventory(self):
        with tempfile.TemporaryDirectory() as t:
            run = Path(t) / 'run_120000'
            lookup(run / '_by_app/HTTPS/hostname.xlsx', [['192.0.2.1', 443, 'HTTPS', True, 'web01', 's1', '', '']])
            self.write_inventory(run / 'inventory.xlsx')
            self.assertEqual(read_parent_candidates(run / 'inventory.xlsx'), ['DNS', 'FTP'])
            summary = convert_run(run, Path(t) / 'review.xlsx')
            self.assertEqual(summary['parent_candidates'], 2)
            w = load_workbook(Path(t) / 'review.xlsx')
            names = [r[0] for r in w['부모 목록'].iter_rows(min_row=2, values_only=True)]
            self.assertEqual(names, ['TCP', 'UDP', 'SCTP', 'HTTP', 'HTTPS', 'DNS', 'FTP'])
            formulas = [dv.formula1 for dv in w['Registration'].data_validations.dataValidation]
            self.assertIn("'부모 목록'!$A$2:$A$8", formulas)
            w.close()

    def test_without_inventory_fixed_list(self):
        with tempfile.TemporaryDirectory() as t:
            run = Path(t) / 'run_120000'
            lookup(run / '_by_app/HTTPS/hostname.xlsx', [['192.0.2.1', 443, 'HTTPS', True, 'web01', 's1', '', '']])
            convert_run(run, Path(t) / 'review.xlsx')
            w = load_workbook(Path(t) / 'review.xlsx')
            self.assertNotIn('부모 목록', w.sheetnames)
            formulas = [dv.formula1 for dv in w['Registration'].data_validations.dataValidation]
            self.assertIn('"TCP,UDP,SCTP,HTTP,HTTPS"', formulas)
            w.close()


if __name__ == '__main__':
    unittest.main()
