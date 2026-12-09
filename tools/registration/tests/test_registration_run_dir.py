import os
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from make_registration import convert_run, find_run_hostname_files


def lookup(path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    w = Workbook(); s = w.active; s.title = 'Hostname_Lookup'
    s.append(['IP', 'Port', 'Application', 'Found', 'Hostname', 'Site', 'Source URL', 'Error'])
    for r in rows:
        s.append(r)
    w.save(path); w.close()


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
            summary = convert_run(run)
            out = run / 'registration_review.xlsx'
            self.assertEqual(summary['output'], str(out))
            self.assertEqual(summary['written'], 2)
            self.assertEqual(summary['skipped_no_hostname'], 1)
            rows = review_rows(out)
            self.assertEqual([r['Application'] for r in rows], ['HTTPS', 'TCP_OTHER'])
            self.assertEqual(rows[0]['Source Sheet'], 'HTTPS/hostname.xlsx:Hostname_Lookup')
            self.assertTrue(all(r['Register'] == 'N' for r in rows))
            with self.assertRaises(ValueError):
                convert_run(run)  # 검토본을 덮어쓰지 않음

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
            convert_run(day)
            row = review_rows(day / 'registration_review.xlsx')[0]
            self.assertIn('Port 0', row['Review'])

    def test_empty_run_dir_is_error(self):
        with tempfile.TemporaryDirectory() as t:
            with self.assertRaises(ValueError):
                convert_run(Path(t))
            with self.assertRaises(ValueError):
                convert_run(Path(t) / 'missing')


if __name__ == '__main__':
    unittest.main()
