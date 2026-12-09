import os
import tempfile
import unittest
from pathlib import Path

import yaml
from openpyxl import Workbook, load_workbook

from make_registration import convert, convert_run, find_run_hostname_files
from registration_rules import read_excel


def lookup(path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    w = Workbook(); s = w.active; s.title = 'Hostname_Lookup'
    s.append(['IP', 'Port', 'Application', 'Found', 'Hostname', 'Site', 'Source URL', 'Error'])
    for r in rows:
        s.append(r)
    w.save(path); w.close()


def write_detail_targets(path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    targets = [{'enabled': r[3] if len(r) > 3 else True, 'device': r[0], 'interface': r[1], 'application': r[2]} for r in rows]
    path.write_text(yaml.safe_dump({'targets': targets}), encoding='utf-8')


def review_rows(path):
    w = load_workbook(path); s = w['Registration']
    head = [c.value for c in s[1]]
    rows = [dict(zip(head, [c.value for c in r])) for r in s.iter_rows(min_row=2)]
    w.close()
    return rows


class RunDirTests(unittest.TestCase):
    def test_pipeline_run_merges_all_apps_into_one_review(self):
        with tempfile.TemporaryDirectory() as t:
            run = Path(t) / 'run_120000'
            lookup(run / '_by_app/TCP_OTHER/hostname.xlsx', [['10.0.0.1', 9001, 'TCP_OTHER', True, 'db01', 's1', '', ''],
                                                           ['10.0.0.2', 9001, 'TCP_OTHER', False, '', '', '', '']])
            lookup(run / '_by_app/HTTPS/hostname.xlsx', [['10.0.0.3', 443, 'HTTPS', True, 'web01', 's1', '', '']])
            write_detail_targets(run / 'detail_targets.yaml', [('DEV1', 'if1', 'TCP_OTHER'), ('DEV1', 'if2', 'HTTPS'), ('DEV1', 'if1', 'MYAPP', False)])
            summary = convert_run(run)
            out = run / 'registration_review_MULTI_2if_2apps.xlsx'
            self.assertEqual(summary['output'], str(out))
            self.assertEqual(summary['written'], 2)
            self.assertEqual(summary['skipped_no_hostname'], 1)
            rows = review_rows(out)
            self.assertEqual([r['관측 Application'] for r in rows], ['HTTPS', 'TCP_OTHER'])
            self.assertEqual(rows[0]['Source'], 'HTTPS/hostname.xlsx:Hostname_Lookup!2')
            self.assertTrue(all(r['Register'] == 'N' for r in rows))
            # 같은 이름이 있으면 덮어쓰지 않고 _2를 붙임
            self.assertEqual(convert_run(run)['output'], str(run / 'registration_review_MULTI_2if_2apps_2.xlsx'))
            # --output으로 준 파일은 이미 있으면 멈춤
            with self.assertRaises(ValueError):
                convert_run(run, out)

    def test_latest_rerun_file_is_used_per_app(self):
        with tempfile.TemporaryDirectory() as t:
            run = Path(t) / 'run_120000'
            old = run / '_by_app/HTTPS/hostname.xlsx'
            new = run / '_by_app/HTTPS/hostname_rerun.xlsx'
            lookup(old, [['10.0.0.3', 443, 'HTTPS', False, '', '', '', 'timeout']])
            lookup(new, [['10.0.0.3', 443, 'HTTPS', True, 'web01', 's1', '', '']])
            os.utime(old, (1, 1))
            self.assertEqual(find_run_hostname_files(run), [new])
            summary = convert_run(run, Path(t) / 'review.xlsx')
            self.assertEqual(summary['written'], 1)

    def test_step_layout_date_folder_and_port_zero_review(self):
        with tempfile.TemporaryDirectory() as t:
            day = Path(t) / '20261209'
            lookup(day / '05_hostname/TCP_OTHER/hostname_lookup.xlsx', [['10.0.0.1', 0, 'TCP_OTHER', True, 'db01', 's1', '', '']])
            write_detail_targets(day / '02_targets/detail_targets_filtered.yaml', [('DEV 1', 'if1', 'TCP_OTHER')])
            out = convert_run(day)['output']
            self.assertEqual(Path(out).name, 'registration_review_DEV_1_if1_TCP_OTHER.xlsx')
            row = review_rows(out)[0]
            self.assertIn('Port 0', row['Review'])

    def test_single_input_auto_name_and_no_run_info(self):
        with tempfile.TemporaryDirectory() as t:
            run = Path(t) / 'run_120000'
            src = run / '_by_app/HTTPS/hostname.xlsx'
            lookup(src, [['10.0.0.3', 443, 'HTTPS', True, 'web01', 's1', '', '']])
            write_detail_targets(run / 'detail_targets.yaml', [('DEV1', 'if2', 'HTTPS'), ('DEV1', 'if1', 'TCP_OTHER')])
            self.assertEqual(Path(convert(src)['output']).name, 'registration_review_DEV1_if2_HTTPS.xlsx')
            (run / 'detail_targets.yaml').unlink()
            self.assertEqual(Path(convert(src)['output']).name, 'registration_review_HTTPS.xlsx')

    def test_same_ip_port_merged_and_layout(self):
        with tempfile.TemporaryDirectory() as t:
            run = Path(t) / 'run_120000'
            lookup(run / '_by_app/HTTP/hostname.xlsx', [['192.168.0.20', 80, 'HTTP', True, 'app-01', 's1', 'u1', '']])
            lookup(run / '_by_app/HTTPS/hostname.xlsx', [['192.168.0.20', 80, 'HTTPS', True, 'app-01', 's2', 'u2', ''],
                                                       ['192.168.0.20', 443, 'HTTPS', True, 'app-01', 's1', 'u3', '']])
            lookup(run / '_by_app/TFTP/hostname.xlsx', [['192.168.0.10', 69, 'TFTP', True, 'gw-01', 's1', '', ''],
                                                      ['192.168.0.10', 69, 'TFTP', True, 'gw-01b', 's2', '', 'timeout']])
            summary = convert_run(run, Path(t) / 'review.xlsx')
            self.assertEqual((summary['found_rows'], summary['written']), (5, 3))
            rows = {(r['IP'], r['Port']): r for r in review_rows(Path(t) / 'review.xlsx')}
            self.assertEqual(rows[('192.168.0.20', '80')]['관측 Application'], 'HTTP, HTTPS')
            self.assertIsNone(rows[('192.168.0.20', '80')]['Review'])  # 확인할 점 없음
            self.assertEqual(rows[('192.168.0.20', '443')]['관측 Application'], 'HTTPS')  # Port가 다르면 따로
            self.assertEqual(rows[('192.168.0.10', '69')]['Hostname'], 'gw-01, gw-01b')
            self.assertIn('Hostname이 여러 개', rows[('192.168.0.10', '69')]['Review'])
            self.assertIn('조회 Error', rows[('192.168.0.10', '69')]['Review'])

            w = load_workbook(Path(t) / 'review.xlsx')
            ws = w['Registration']
            head = [c.value for c in ws[1]]
            self.assertEqual(head[:11], ['Register', 'ApplicationName', 'RegistrationType', 'ParentApplication', 'Protocol',
                                         'IP', 'Port', 'Hostname', '관측 Application', 'Review', 'Description'])
            hidden_idx = {i for d in ws.column_dimensions.values() if d.hidden for i in range(d.min, d.max + 1)}
            hidden = [h for i, h in enumerate(head, 1) if i in hidden_idx]
            self.assertIn('ClientAddresses', hidden)
            self.assertIn('Source URL', hidden)
            self.assertNotIn('Hostname', hidden)
            self.assertIsNotNone(ws['A1'].comment)
            self.assertIn('안내', w.sheetnames)
            self.assertTrue(ws.conditional_formatting)
            # 사람이 채운 뒤 등록 도구가 그대로 읽는지
            col = {h: i for i, h in enumerate(head, 1)}
            for k, v in {'Register': 'Y', 'ApplicationName': 'APP_01', 'RegistrationType': 'SBA', 'ParentApplication': 'TCP', 'Protocol': 'TCP'}.items():
                ws.cell(2, col[k], v)
            w.save(Path(t) / 'approved.xlsx'); w.close()
            groups = read_excel(Path(t) / 'approved.xlsx')
            self.assertEqual(groups[0]['name'], 'APP_01')

    def test_empty_run_dir_is_error(self):
        with tempfile.TemporaryDirectory() as t:
            with self.assertRaises(ValueError):
                convert_run(Path(t))
            with self.assertRaises(ValueError):
                convert_run(Path(t) / 'missing')


if __name__ == '__main__':
    unittest.main()
