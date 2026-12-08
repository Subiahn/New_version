"""plan_sync에 추가한 사전 검사와 적용 중 실패 기록 테스트."""
import json
import os
import sys
import tempfile
import unittest
import urllib.error
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import Workbook

import netscout_sync
from registration_rules import HEADERS, row_fields
from sync_planner import plan_sync

INVENTORY = [{'ApplicationShortName': 'HTTPS'}, {'ApplicationShortName': 'HTTP'}]


def group(**row):
    values = dict(Register='Y', ApplicationName='APP_A', RegistrationType='SBA',
                  ParentApplication='TCP', Protocol='TCP', IP='192.0.2.10', Port='8443')
    values.update(row)
    mode, fields = row_fields(values)
    return {'name': fields['ApplicationShortName'], 'mode': mode, 'fields': fields, 'rows': [2]}


def actions(plan):
    return [(item['action'], item['name']) for item in plan]


class PlanChecksTests(unittest.TestCase):
    def test_same_file_address_overlap_is_conflict(self):
        plan = plan_sync([group(), group(ApplicationName='APP_B', Port='9443')], INVENTORY)
        self.assertEqual(actions(plan), [('CREATE', 'APP_A'), ('CONFLICT', 'APP_B')])
        self.assertIn('same input file', plan[1]['message'])

    def test_same_file_subnet_overlap_is_conflict(self):
        plan = plan_sync([group(IP='192.0.2.0/24'), group(ApplicationName='APP_B', IP='192.0.2.10')], INVENTORY)
        self.assertEqual(plan[1]['action'], 'CONFLICT')

    def test_same_file_different_addresses_ok(self):
        plan = plan_sync([group(), group(ApplicationName='APP_B', IP='192.0.2.11')], INVENTORY)
        self.assertEqual(actions(plan), [('CREATE', 'APP_A'), ('CREATE', 'APP_B')])

    def test_same_file_overlap_with_planned_add_ip(self):
        existing = INVENTORY + [{'ApplicationShortName': 'APP_A', 'ApplicationType': 'Server-based Apps',
                                 'ParentApplication': 'TCP', 'ServerAddresses': '192.0.2.10/32',
                                 'ServerPortRange': '8443'}]
        plan = plan_sync([group(IP='192.0.2.10,192.0.2.20'), group(ApplicationName='APP_B', IP='192.0.2.20')], existing)
        self.assertEqual(actions(plan), [('ADD_IP', 'APP_A'), ('CONFLICT', 'APP_B')])

    def test_missing_parent_is_conflict(self):
        plan = plan_sync([group(RegistrationType='CHILD', ParentApplication='NO_SUCH_APP', Protocol='', Port='')], INVENTORY)
        self.assertEqual(plan[0]['action'], 'CONFLICT')
        self.assertIn('Parent application not found', plan[0]['message'])

    def test_existing_parent_ok(self):
        plan = plan_sync([group(RegistrationType='CHILD', ParentApplication='https', Protocol='', Port='')], INVENTORY)
        self.assertEqual(plan[0]['action'], 'CREATE')

    def test_base_protocol_parent_ok(self):
        self.assertEqual(plan_sync([group()], INVENTORY)[0]['action'], 'CREATE')

    def test_duplicate_url_against_inventory(self):
        existing = INVENTORY + [{'ApplicationShortName': 'U1', 'URLAddress': 'https://a.example/x'}]
        url = dict(RegistrationType='URL', ParentApplication='HTTPS', Protocol='', IP='', Port='', URLAddress='https://a.example/x')
        plan = plan_sync([group(ApplicationName='U2', **url)], existing)
        self.assertEqual(plan[0]['action'], 'CONFLICT')
        self.assertIn('URL already used', plan[0]['message'])

    def test_duplicate_url_in_same_file(self):
        url = dict(RegistrationType='URL', ParentApplication='HTTPS', Protocol='', IP='', Port='', URLAddress='https://a.example/x')
        plan = plan_sync([group(ApplicationName='U1', **url), group(ApplicationName='U2', **url)], INVENTORY)
        self.assertEqual(actions(plan), [('CREATE', 'U1'), ('CONFLICT', 'U2')])


class Response:
    def __init__(self, body):
        self.body, self.status = body, 200
    def __enter__(self): return self
    def __exit__(self, *args): pass
    def read(self): return self.body


INVENTORY_XML = b'''<ApplicationConfigurations><ApplicationConfiguration>
<ApplicationShortName>HTTPS</ApplicationShortName></ApplicationConfiguration></ApplicationConfigurations>'''


class ApplyFailureTests(unittest.TestCase):
    def test_failed_write_is_recorded_and_rest_not_attempted(self):
        with tempfile.TemporaryDirectory() as temp:
            workbook = Path(temp) / 'sync.xlsx'
            w = Workbook(); sheet = w.active; sheet.append(HEADERS)
            for name, ip in (('APP_A', '192.0.2.10'), ('APP_B', '192.0.2.11')):
                row = dict(Register='Y', ApplicationName=name, RegistrationType='SBA', ParentApplication='TCP',
                           Protocol='TCP', IP=ip, Port='8443')
                sheet.append([row.get(h, '') for h in HEADERS])
            w.save(workbook); w.close()
            error = urllib.error.HTTPError('https://example.test', 422, 'bad', {}, None)
            error.read = lambda: b'<error/>'
            opener = Mock(); opener.open.side_effect = [Response(INVENTORY_XML), error]
            old = os.getcwd()
            try:
                os.chdir(temp)
                argv = ['netscout_sync.py', '--input', str(workbook), '--base-url', 'https://example.test:8443',
                        '--username', 'tester', '--apply']
                with patch.object(sys, 'argv', argv), patch.dict(os.environ, {'NETSCOUT_PASSWORD': 'test-only'}), \
                     patch('builtins.input', return_value='SYNC'), \
                     patch('urllib.request.build_opener', return_value=opener), \
                     self.assertRaises(ValueError):
                    netscout_sync.main()
                results_file = next(Path(temp, 'results').glob('sync_*/results.json'))
                results = json.loads(results_file.read_text(encoding='utf-8'))
                self.assertEqual([(r['name'], r['status']) for r in results],
                                 [('APP_A', 'FAILED'), ('APP_B', 'NOT_ATTEMPTED')])
                self.assertIn('HTTP 422', results[0]['error'])
            finally:
                os.chdir(old)


if __name__ == '__main__':
    unittest.main()
