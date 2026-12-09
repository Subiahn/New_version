"""netscout_sync.py의 --config/--env 연결 정보 결정 테스트."""
import os
import tempfile
import unittest
from argparse import Namespace
from pathlib import Path

from netscout_sync import resolve_connection


def args(**kw):
    base = dict(config=None, env=None, base_url=None, username=None, ca_file=None, insecure=False)
    base.update(kw)
    return Namespace(**base)


def no_prompt(_):
    raise AssertionError('prompt should not be used')


class ResolveConnectionTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.cfg = self.dir / 'config.yaml'
        self.cfg.write_text('netscout:\n  base_url: "https://ns.example:8443/"\n  auth_type: basic\n  verify_ssl: true\n', encoding='utf-8')
        self.env = self.dir / 'env'
        self.env.write_text('NETSCOUT_USERNAME=reader\nNETSCOUT_PASSWORD=read-pw\n', encoding='utf-8')

    def tearDown(self):
        self.tmp.cleanup()

    def test_config_and_env_file(self):
        url, user, pw, ca, insecure, summary = resolve_connection(args(config=self.cfg, env=self.env), {}, no_prompt)
        self.assertEqual((url, user, pw, ca, insecure), ('https://ns.example:8443', 'reader', 'read-pw', None, False))
        self.assertNotIn('read-pw', summary)

    def test_sync_account_preferred(self):
        self.env.write_text(self.env.read_text() + 'NETSCOUT_SYNC_USERNAME=admin\nNETSCOUT_SYNC_PASSWORD=admin-pw\n', encoding='utf-8')
        _, user, pw, *_ = resolve_connection(args(config=self.cfg, env=self.env), {}, no_prompt)
        self.assertEqual((user, pw), ('admin', 'admin-pw'))

    def test_explicit_username_never_uses_file_password(self):
        _, user, pw, *_ = resolve_connection(args(config=self.cfg, env=self.env, username='other'), {}, lambda _: 'typed')
        self.assertEqual((user, pw), ('other', 'typed'))

    def test_environment_password_wins(self):
        *_, summary = resolve_connection(args(config=self.cfg, env=self.env), {'NETSCOUT_PASSWORD': 'shell-pw'}, no_prompt)
        self.assertIn('environment NETSCOUT_PASSWORD', summary)

    def test_command_options_override_config(self):
        url, _, _, ca, insecure, _ = resolve_connection(
            args(config=self.cfg, env=self.env, base_url='https://other:8443', ca_file='ca.pem'), {}, no_prompt)
        self.assertEqual((url, ca, insecure), ('https://other:8443', 'ca.pem', False))

    def test_verify_ssl_false_and_ca_file_from_config(self):
        self.cfg.write_text('netscout:\n  base_url: "https://ns:8443"\n  verify_ssl: false\n', encoding='utf-8')
        *_, ca, insecure, _ = resolve_connection(args(config=self.cfg, env=self.env), {}, no_prompt)
        self.assertEqual((ca, insecure), (None, True))
        self.cfg.write_text('netscout:\n  base_url: "https://ns:8443"\n  verify_ssl: false\n  ca_file: "./ca.pem"\n', encoding='utf-8')
        *_, ca, insecure, _ = resolve_connection(args(config=self.cfg, env=self.env), {}, no_prompt)
        self.assertEqual((ca, insecure), ('./ca.pem', False))

    def test_default_env_path_with_config(self):
        cwd = os.getcwd()
        try:
            os.chdir(self.dir)
            (self.dir / 'config').mkdir()
            (self.dir / 'config/.env.local').write_text('NETSCOUT_USERNAME=dflt\nNETSCOUT_PASSWORD=p\n', encoding='utf-8')
            _, user, *_ = resolve_connection(args(config=self.cfg), {}, no_prompt)
            self.assertEqual(user, 'dflt')
        finally:
            os.chdir(cwd)

    def test_missing_server_or_files(self):
        with self.assertRaisesRegex(ValueError, 'Server is not set'):
            resolve_connection(args(username='u'), {}, lambda _: 'p')
        with self.assertRaisesRegex(ValueError, 'Config file not found'):
            resolve_connection(args(config=self.dir / 'nope.yaml'), {}, no_prompt)
        with self.assertRaisesRegex(ValueError, 'Env file not found'):
            resolve_connection(args(config=self.cfg, env=self.dir / 'nope'), {}, no_prompt)

    def test_old_style_options_still_work(self):
        url, user, pw, *_ = resolve_connection(args(base_url='https://ns:8443', username='u'), {'NETSCOUT_PASSWORD': 'p'}, no_prompt)
        self.assertEqual((url, user, pw), ('https://ns:8443', 'u', 'p'))


if __name__ == '__main__':
    unittest.main()
