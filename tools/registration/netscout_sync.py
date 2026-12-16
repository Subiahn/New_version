"""Plan and optionally apply safe NETSCOUT application creates and additive updates."""
import argparse
import getpass
import json
import os
import sys
from datetime import datetime
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT / 'src') not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT / 'src'))
# 설치된 패키지를 우선하고, 없을 때만 vendor를 사용한다.
if str(PROJECT_ROOT / 'vendor') not in sys.path:
    sys.path.append(str(PROJECT_ROOT / 'vendor'))

from netscout_api import NetscoutClient
from registration_rules import parse_response, read_excel, verify, xml_for
from sync_planner import plan_sync


DEFAULT_ENV_PATH = Path('config/.env.local')
LEGACY_ENV_PATH = Path('.env.local')


def read_env_file(path):
    """KEY=VALUE 형식의 계정 파일을 읽는다 (환경변수는 바꾸지 않음)."""
    values = {}
    for line in Path(path).read_text(encoding='utf-8').splitlines():
        line = line.strip()
        if line and not line.startswith('#') and '=' in line:
            key, value = line.split('=', 1)
            values[key.strip()] = value.strip().strip('"').strip("'")
    return values


def read_config(path):
    import yaml
    path = Path(path)
    if not path.is_file():
        raise ValueError(f'Config file not found: {path}')
    data = yaml.safe_load(path.read_text(encoding='utf-8')) or {}
    return data.get('netscout') or {}


def resolve_connection(args, environ=None, ask=getpass.getpass):
    """서버·인증서·계정을 정한다. 우선순위: 명령 옵션 > --config/--env 파일 > 실행 중 입력.

    - 서버: --base-url > config의 netscout.base_url
    - 인증서: --ca-file / --insecure > config의 netscout.ca_file / verify_ssl: false
    - 계정: --username > 계정 파일의 NETSCOUT_SYNC_USERNAME(등록 전용) > NETSCOUT_USERNAME
    - 비밀번호: 환경변수 NETSCOUT_PASSWORD > 계정 파일에서 위 계정과 짝인 비밀번호 > 입력
      (--username을 직접 주면 파일의 비밀번호는 쓰지 않는다. 다른 계정의 비밀번호가 섞이지 않게)
    """
    environ = os.environ if environ is None else environ
    netscout = read_config(args.config) if args.config else {}
    env_path = Path(args.env) if args.env else None
    if env_path is None and args.config:
        env_path = DEFAULT_ENV_PATH if DEFAULT_ENV_PATH.is_file() else LEGACY_ENV_PATH if LEGACY_ENV_PATH.is_file() else None
    if env_path is not None and not env_path.is_file():
        raise ValueError(f'Env file not found: {env_path}')
    env_values = read_env_file(env_path) if env_path else {}

    base_url = (args.base_url or str(netscout.get('base_url') or '')).rstrip('/')
    if not base_url:
        raise ValueError('Server is not set: use --base-url or --config with netscout.base_url')
    ca_file = args.ca_file or netscout.get('ca_file') or None
    insecure = bool(args.insecure)
    if not args.ca_file and not args.insecure and netscout.get('verify_ssl') is False and not netscout.get('ca_file'):
        insecure = True
    if ca_file and insecure and args.insecure:
        ca_file = None  # 명령 옵션 --insecure가 config의 ca_file보다 우선

    password_key = None
    if args.username:
        username, user_source = args.username, '--username'
    elif env_values.get('NETSCOUT_SYNC_USERNAME'):
        username, user_source, password_key = env_values['NETSCOUT_SYNC_USERNAME'], f'{env_path} (NETSCOUT_SYNC_USERNAME)', 'NETSCOUT_SYNC_PASSWORD'
    elif env_values.get('NETSCOUT_USERNAME'):
        username, user_source, password_key = env_values['NETSCOUT_USERNAME'], f'{env_path} (NETSCOUT_USERNAME)', 'NETSCOUT_PASSWORD'
    else:
        raise ValueError('Username is not set: use --username, or --config/--env with NETSCOUT_USERNAME in the env file')

    if environ.get('NETSCOUT_PASSWORD'):
        password, password_source = environ['NETSCOUT_PASSWORD'], 'environment NETSCOUT_PASSWORD'
    elif password_key and env_values.get(password_key):
        password, password_source = env_values[password_key], f'{env_path} ({password_key})'
    else:
        password, password_source = ask('NETSCOUT password: '), 'prompt'
    tls = f'ca-file {ca_file}' if ca_file else 'insecure (no certificate check)' if insecure else 'system CA'
    summary = f'Server {base_url} | user {username} [{user_source}] | password [{password_source}] | TLS {tls}'
    if str(netscout.get('auth_type', 'basic')).lower() != 'basic':
        summary += ' | note: registration always uses basic auth (username/password)'
    return base_url, username, password, ca_file, insecure, summary


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--input', required=True)
    parser.add_argument('--config', help='Use netscout.base_url, verify_ssl, ca_file from this YAML (e.g. config/config.test.yaml)')
    parser.add_argument('--env', help='Account file. Default with --config: config/.env.local (or .env.local). '
                        'Uses NETSCOUT_SYNC_USERNAME/PASSWORD if present, else NETSCOUT_USERNAME/PASSWORD')
    parser.add_argument('--base-url', help='https://host:port (overrides --config)')
    parser.add_argument('--username', help='Overrides the account file; password then comes from NETSCOUT_PASSWORD or a prompt')
    parser.add_argument('--apply', action='store_true', help='Apply CREATE and additive PUT actions')
    parser.add_argument('--ca-file', help='CA certificate file (overrides netscout.ca_file)')
    parser.add_argument('--insecure', action='store_true', help='Skip certificate check (test servers only)')
    args = parser.parse_args()
    # Excel을 먼저 확인한다: 파일·입력 오류는 서버 접속이나 비밀번호 입력 전에 알려준다.
    if not Path(args.input).is_file():
        raise ValueError(f'Input file not found: {args.input}')
    groups = read_excel(args.input)
    base_url, username, password, ca_file, insecure, summary = resolve_connection(args)
    print(summary)
    out = Path('results') / ('sync_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f'))
    out.mkdir(parents=True)
    def http_error(status, body):
        (out / 'last_http_error.txt').write_bytes(body)
    client = NetscoutClient(base_url, username, password, ca_file, insecure, http_error)
    inventory = parse_response(client.get_all())
    plan = plan_sync(groups, inventory)
    public = [{**{k: item[k] for k in ('action', 'name', 'message')}, 'same_ip_apps': item.get('related', [])}
              for item in plan]
    (out / 'plan.json').write_text(json.dumps(public, ensure_ascii=False, indent=2), encoding='utf-8')
    for item in public:
        print(f"{item['action']:<16} {item['name']}: {item['message']}")
        # 같은 IP(대역 포함)를 이미 쓰는 앱. 포트가 다르면 CONFLICT는 아니지만, NETSCOUT가 거부하면 여기서 원인을 찾는다
        for other in item['same_ip_apps']:
            print(f"{'':<16}   same IP in: {other}")
    actionable = [x for x in plan if x['action'] == 'CREATE' or x['action'].startswith('ADD_')]
    if not args.apply:
        print(f'Plan only; {len(actionable)} applicable change(s). Results: {out}')
        return
    conflicts = [x for x in plan if x['action'] == 'CONFLICT']
    if conflicts:
        raise ValueError('Conflicts exist; no changes applied')
    if not actionable:
        print('No changes required.')
        return
    if input('Type SYNC to apply the plan: ') != 'SYNC':
        print('Cancelled; no writes performed.')
        return
    results = []
    for item in actionable:
        record = {'action': item['action'], 'name': item['name'], 'status': 'UNKNOWN'}
        results.append(record)
        (out / 'results.json').write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding='utf-8')
        payload_group = item['group'] if item['action'] == 'CREATE' else item['update_group']
        payload = xml_for(payload_group)
        (out / f"{len(results):04d}_{item['action']}.xml").write_bytes(payload)
        try:
            client.last_status, client.last_body = None, b''
            try:
                if item['action'] == 'CREATE':
                    client.create(payload)
                else:
                    client.update(item['name'], payload)
            finally:
                # 장비 응답을 항상 남긴다 (207 Multi-Status 본문 등 확인용)
                record['http_status'] = client.last_status
                if client.last_body:
                    (out / f"{len(results):04d}_{item['action']}_response.xml").write_bytes(client.last_body)
            record['status'] = 'WRITTEN'
            current = parse_response(client.get_all())
            verify(item.get('verify_group', item['group']), current)
            record['status'] = 'VERIFIED'
        except Exception as exc:
            # Stop at the first failure. Earlier items stay applied; results.json shows exactly where it stopped.
            record['status'] = 'FAILED' if record['status'] == 'UNKNOWN' else 'WRITTEN_NOT_VERIFIED'
            record['error'] = str(exc)
            skipped = [{'action': x['action'], 'name': x['name'], 'status': 'NOT_ATTEMPTED'}
                       for x in actionable[len(results):]]
            (out / 'results.json').write_text(json.dumps(results + skipped, ensure_ascii=False, indent=2), encoding='utf-8')
            if item.get('related'):
                record['same_ip_apps'] = item['related']
                (out / 'results.json').write_text(json.dumps(results + skipped, ensure_ascii=False, indent=2), encoding='utf-8')
            print(f"Stopped at {item['name']} ({record['status']}): {exc}")
            for other in item.get('related', []):
                print(f"    same IP in: {other}")
            if not item.get('related'):
                print('    (no other application uses this IP in the inventory read before apply)')
            print(f"{len(results) - 1} earlier change(s) were applied. Results: {out}")
            raise
        (out / 'results.json').write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding='utf-8')
    print(f'Applied and verified {len(results)} change(s). Results: {out}')


if __name__ == '__main__':
    try:
        main()
    except Exception as exc:
        print(f'ERROR: {exc}')
        raise SystemExit(1) from None
