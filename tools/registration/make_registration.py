"""Convert hostname lookup Excel to a registration review spreadsheet; never calls an API.
Python 3.10+, openpyxl. No application names are generated.

The review file is written as an Excel "XML Spreadsheet 2003" (.xml) so that saving it in Excel
does not trigger the company DRM that encrypts .xlsx files.
"""
import sys
from pathlib import Path
PROJECT_ROOT = Path(__file__).resolve().parents[2]
# 설치된 패키지를 우선하고, 없을 때만 vendor를 사용한다.
if str(PROJECT_ROOT / 'vendor') not in sys.path:
    sys.path.append(str(PROJECT_ROOT / 'vendor'))
import argparse
import ipaddress
import re
import yaml
from openpyxl import load_workbook
from registration_rules import HEADERS, text
from spreadsheet_xml import Sheet, Style, quote_sheet, r1c1, read_tables, write_workbook

# 검토 Excel 열 배치. 등록 도구(registration_rules.read_excel)는 열 이름으로 읽으므로 순서는 자유롭다.
OBSERVED = '관측 TypeCode'      # Detail/Hostname 결과의 Application 값 (NETSCOUT ApplicationTypeCode)
OBSERVED_NAME = '관측 ShortName'  # inventory에서 찾은 같은 Application의 ApplicationShortName
INPUT_COLUMNS = ['Register', 'ApplicationName', 'RegistrationType', 'ParentApplication', 'Protocol', 'IP', 'Port']
INFO_COLUMNS = ['Hostname', OBSERVED, OBSERVED_NAME, 'Review', 'Description']
OPTIONAL_COLUMNS = [h for h in HEADERS if h not in INPUT_COLUMNS and h != 'Description']
SOURCE_COLUMNS = ['Found', 'Site', 'Source URL', 'Error', 'Source']
COLUMNS = INPUT_COLUMNS + INFO_COLUMNS + OPTIONAL_COLUMNS + SOURCE_COLUMNS
EXTRA = INFO_COLUMNS[:-1] + SOURCE_COLUMNS  # 등록에 쓰지 않는 참고 칸 (registration_rules.META와 맞춤)

HELP = {
    'Register': '등록할 행은 Y. N이나 빈 칸은 무시합니다.',
    'ApplicationName': '등록할 이름 (최대 32자, ` ~ ! @ # $ % ^ & * + = | \\ " \' < > ? 불가). 같은 이름의 행은 IP만 합쳐 하나로 등록되고, 나머지 칸은 같아야 합니다.',
    'RegistrationType': 'SBA: 서버 IP+Port / WKA: Port만 / CHILD: 기존 앱 아래 Host / URL',
    'ParentApplication': 'SBA: TCP·UDP·SCTP 또는 HTTP·HTTPS 등 기존 앱 / WKA: TCP·UDP·SCTP / CHILD: NETSCOUT에 있는 Well Known App(예: HTTPS, FTP) / URL: HTTP·HTTPS. 목록은 부모 목록 시트(run 폴더 inventory 기준). 직접 입력도 가능',
    'Protocol': '비워도 됩니다. 부모가 TCP·UDP·SCTP면 그 값이 자동으로 쓰이고, 넣으면 부모와 같아야 합니다. 부모가 HTTP 등 앱이면 비웁니다. CHILD·URL은 쓰지 않습니다.',
    'IP': 'SBA·CHILD 필수, WKA는 비움. 여러 개는 쉼표. CIDR 가능 (10.1.1.0/24)',
    'Port': 'SBA·WKA 필수, URL은 비움. 443 / 8080-8090 / 443,8443. 0은 실제 포트로 고침',
    'Hostname': '사내 조회 사이트에서 찾은 Hostname (참고)',
    OBSERVED: '이 IP:Port가 관측된 Application의 TypeCode(조회 결과 값 그대로). 같은 IP:Port는 한 행으로 합쳐짐 (참고)',
    OBSERVED_NAME: '관측 TypeCode의 ApplicationShortName (inventory 기준, 같은 순서). ? 는 inventory에서 못 찾음 (참고)',
    'Review': '확인할 점. 비어 있으면 특이사항 없음',
    'Description': '선택. NETSCOUT의 설명(ApplicationLongName). URL 유형은 비움',
}

GUIDE_ROWS = [
    ['항목', 'SBA', 'WKA', 'CHILD', 'URL', '설명'],
    ['RegistrationType', 'SBA', 'WKA', 'CHILD', 'URL', 'SBA: 서버 IP+Port로 분류 / WKA: Port만 / CHILD: 기존 앱 아래 Host 주소 / URL'],
    ['ParentApplication', 'TCP·UDP·SCTP 또는 HTTP·HTTPS 등', 'TCP·UDP·SCTP', 'Well Known App (예: HTTPS, FTP)', 'HTTP·HTTPS', 'CHILD 부모는 NETSCOUT에 있는 Well Known App이어야 함 (SBA·URL 앱 아래는 불가). 부모 목록 시트 참고'],
    ['Protocol', '비워도 됨', '비워도 됨', '쓰지 않음', '쓰지 않음', 'API에는 이 칸이 없고 부모로 정해짐. 비우면 부모 값이 자동으로 쓰이고, 넣으면 부모와 같아야 함'],
    ['IP', '필수', '비움', '필수', '선택 (IPv4는 단일 IP)', '여러 개는 쉼표. CIDR은 네트워크 주소로 (10.1.1.0/24)'],
    ['Port', '필수', '필수 (1개)', '선택', '비움', '443, 8080-8090, 443,8443 (1~65535)'],
    ['URLAddress', '', '', '', '필수', '부모와 같은 scheme (https://...)'],
    [],
    ['■ 입력 순서'],
    ['1', '등록할 행의 Register를 Y로 바꿉니다.'],
    ['2', 'ApplicationName, RegistrationType, ParentApplication을 채웁니다(Protocol은 비워도 됨). 빨간 칸은 아직 비어 있는 필수 칸입니다.'],
    ['3', '검토본은 그대로 두고 승인본을 새 이름으로 저장합니다. 파일 형식은 그대로 "XML 스프레드시트 2003 (*.xml)" (xlsx로 바꾸면 DRM이 걸림). 예: validation_runs/registration_approved_YYYYMMDD.xml'],
    ['4', 'netscout_sync.py로 계획을 확인한 뒤(--apply 없이), 승인 후 --apply로 적용합니다.'],
    [],
    ['■ 주의'],
    ['같은 이름', '같은 ApplicationName의 행은 IP만 합쳐 Application 하나가 됩니다. Port를 포함한 나머지 칸은 모든 행이 같아야 합니다.'],
    ['IP × Port', 'SBA에 IP와 Port를 여러 개 넣으면 모든 IP × 모든 Port 조합이 이 Application으로 분류됩니다. 서버마다 포트가 다르면 이름을 나눠 등록합니다.'],
    ['같은 IP', '같은 서버 IP라도 Port가 다르면 다른 ApplicationName으로 등록할 수 있습니다. IP와 Port가 모두 겹치면(TCP·UDP도 같으면) 계획에서 CONFLICT가 됩니다.'],
    ['합쳐진 행', '같은 IP:Port가 여러 Application·사이트에서 나오면 한 행으로 합쳐 관측 TypeCode·ShortName에 함께 적었습니다. IP만 같고 Port가 다르면 합치지 않습니다.'],
    ['선택 칸', 'ClientAddresses, Logged 등 선택 칸과 출처 칸은 숨겨져 있습니다. Description 열부터 끝까지 열 머리글을 선택하고 마우스 오른쪽 → [숨기기 취소]로 펼칩니다. 열을 지워도 되지만 새 열을 만들어 값을 넣으면 오류가 납니다.'],
    ['Port 0', 'Port 0은 알 수 없는 포트입니다. 실제 포트로 고쳐야 등록할 수 있습니다.'],
    ['저장 형식', '이 파일은 XML 스프레드시트 2003(.xml)입니다. [저장]하면 같은 형식으로 저장되고, "일부 기능이 손실될 수 있습니다" 안내가 나오면 [예]를 누릅니다. 등록 도구는 .xml과 .xlsx를 모두 읽습니다.'],
    [],
    ['■ 부모 목록 시트 보는 법'],
    ['ShortName', 'ParentApplication에 넣는 값입니다. NETSCOUT 화면·API에서 쓰는 Application 이름(ApplicationShortName)입니다.'],
    ['TypeCode', 'NETSCOUT 내부 코드(ApplicationTypeCode)입니다. Registration 시트의 관측 TypeCode와 같은 값이면 그 트래픽이 이 Application으로 분류되고 있다는 뜻입니다.'],
    ['등록 상태', 'ApplicationType(Well Known Apps 등), 상위 부모, 기본 포트(ApplicationPort)·추가 포트, 그룹, 활성 여부를 inventory 그대로 보여줍니다.'],
    ['하위 앱', 'NETSCOUT에서 ParentApplication이 이 부모인 Application 수와 이름(최대 5개)입니다. TCP·UDP는 그 위에 등록된 SBA·WKA, 그 밖의 부모는 CHILD입니다. CHILD로 넣으면 이 부모의 트래픽 중 지정한 IP의 트래픽만 새 이름으로 분류됩니다.'],
    ['기본 부모', 'TCP·UDP·SCTP는 SBA·WKA용 전송 프로토콜, HTTP·HTTPS는 SBA·URL·CHILD용입니다. 목록 맨 위에 있습니다.'],
    ['HTTP 서버 포트', '서버 IP:8080 같은 HTTP 서비스는 SBA / TCP / IP / 8080, 또는 CHILD / HTTP / IP / 8080(추가 포트)로 넣습니다. SBA / HTTP는 Config API가 HTTP 500(getDisplayParent null)으로 거부해, NETSCOUT에 이미 그런 SBA가 있을 때만 계획에서 통과시킵니다. 같은 IP라도 Port가 다르면 다른 이름으로 따로 등록합니다.'],
]
ALIASES = {'ip': 'IP', 'ipaddress': 'IP', 'port': 'Port', 'serverport': 'Port',
           'application': 'Application', 'app': 'Application', 'applications': 'Application',
           'hostname': 'Hostname', 'found': 'Found', 'site': 'Site',
           'sourceurl': 'Source URL', 'error': 'Error', 'protocol': 'Protocol', 'transport': 'Protocol'}

def header(v):
    raw = re.sub(r'[\s_\-]+', '', text(v).lower())
    return ALIASES.get(raw, text(v))

SKIP_HOSTNAMES = ('none', 'null', 'nan', 'n/a', '-', 'not found')
# run 폴더 안에서 Hostname 결과를 찾는 위치: pipeline(_by_app)과 단계별 명령(05_hostname)
RUN_DIR_PATTERNS = ('_by_app/*/hostname*.xlsx', '05_hostname/*/hostname_lookup*.xlsx')


def find_run_hostname_files(run_dir):
    """Application 폴더마다 가장 최근 Hostname 결과 Excel 하나를 고른다 (다시 조회한 결과 포함)."""
    run_dir = Path(run_dir)
    if not run_dir.is_dir():
        raise ValueError(f'Run folder not found: {run_dir}')
    latest = {}
    for pattern in RUN_DIR_PATTERNS:
        for path in run_dir.glob(pattern):
            if path.name.startswith('~$'):
                continue
            key = path.parent
            if key not in latest or path.stat().st_mtime > latest[key].stat().st_mtime:
                latest[key] = path
    if not latest:
        raise ValueError(f'No hostname Excel under {run_dir} (_by_app/<APP>/hostname*.xlsx or 05_hostname/<APP>/hostname_lookup*.xlsx)')
    return [latest[key] for key in sorted(latest, key=lambda k: k.name.casefold())]


def read_source(source, sheet=None, protocol=None, label=None):
    """Hostname 결과 Excel(.xlsx 또는 .xml) 하나에서 Hostname을 찾은 행을 읽는다. 반환: (rows, skipped, sheet)."""
    tables = read_tables(source)
    eligible = []
    for title, table in tables.items():
        headers = [header(v) for v in (table[0][1] if table else [])]
        if {'IP', 'Port', 'Hostname'} <= set(headers) and 'Register' not in headers:
            eligible.append(title)
    where = f'{label}: ' if label else ''
    if sheet:
        if sheet not in eligible:
            raise ValueError(f'{where}Selected sheet must contain IP, Port and Hostname headers in row 1')
    elif len(eligible) == 1:
        sheet = eligible[0]
    else:
        raise ValueError(f'{where}Specify --sheet; eligible sheets: ' + ', '.join(eligible))
    table = tables[sheet]
    headers = [header(v) for v in table[0][1]]
    named = [h for h in headers if h]
    if len(set(named)) != len(named):
        raise ValueError(f'{where}Duplicate or aliased duplicate headers')
    rows, skipped = [], 0
    source_sheet = f'{label}:{sheet}' if label else sheet
    for row_number, values, has_formula in table[1:]:
        d = dict(zip(headers, values))
        host = d.get('Hostname', '')
        if not host or host.casefold() in SKIP_HOSTNAMES:
            skipped += 1
            continue
        # Formula-backed lookup outputs must be exported as values first.
        if has_formula:
            raise ValueError(f'{where}Row {row_number}: formulas found; provide a values-only lookup export')
        transport = (protocol or d.get('Protocol', '')).upper()
        rows.append({'IP': d.get('IP', ''), 'Port': d.get('Port', ''),
                     'Protocol': transport if transport in ('TCP', 'UDP') else '',
                     'Application': d.get('Application', ''), 'Hostname': host, 'Found': d.get('Found', ''),
                     'Site': d.get('Site', ''), 'Source URL': d.get('Source URL', ''), 'Error': d.get('Error', ''),
                     'Source': f'{source_sheet}!{row_number}'})
    return rows, skipped, sheet


def _ip_sort_key(value):
    try:
        return (0, int(ipaddress.ip_address(value)))
    except ValueError:
        return (1, value)


def _port_sort_key(value):
    return (0, int(value)) if value.isdigit() else (1, value)


def _unique(values):
    """빈 값과 중복을 빼고 처음 나온 순서대로 돌려준다."""
    return list(dict.fromkeys(v for v in values if v))


def merge_rows(rows, short_names=None):
    """같은 IP:Port 행을 한 행으로 합친다. IP만 같고 Port가 다르면 합치지 않는다(IP×Port 조합 방지).

    short_names: TypeCode(대문자) → ApplicationShortName. 있으면 관측 ShortName 칸을 같은 순서로 채운다.
    """
    groups = {}
    for row in rows:
        groups.setdefault((row['IP'], row['Port']), []).append(row)
    merged = []
    for (ip, port), items in groups.items():
        apps = sorted(_unique(r['Application'] for r in items), key=str.casefold)
        hosts = _unique(r['Hostname'] for r in items)
        protocols = _unique(r['Protocol'] for r in items)
        errors = _unique(r['Error'] for r in items)
        found = _unique(r['Found'] for r in items)
        review = []
        if not ip or not port:
            review.append('IP 또는 Port 없음')
        elif port == '0':
            review.append('Port 0: 실제 포트 입력 필요')
        if len(hosts) > 1:
            review.append('Hostname이 여러 개')
        if len(protocols) > 1:
            review.append('Protocol이 여러 개')
        if any(f.casefold() in ('false', 'n', 'no', '0') for f in found):
            review.append('Found가 실패인데 Hostname 있음')
        if errors:
            review.append('조회 Error 확인')
        merged.append({
            'Register': 'N', 'IP': ip, 'Port': port, 'Protocol': protocols[0] if len(protocols) == 1 else '',
            'Hostname': ', '.join(hosts), OBSERVED: ', '.join(apps),
            OBSERVED_NAME: ', '.join(short_names.get(a.upper(), '?') for a in apps) if short_names else '',
            'Review': '; '.join(review),
            'Found': ', '.join(found), 'Site': ', '.join(_unique(r['Site'] for r in items)),
            'Source URL': '\n'.join(_unique(r['Source URL'] for r in items)), 'Error': '; '.join(errors),
            'Source': '; '.join(r['Source'] for r in items),
        })
    merged.sort(key=lambda r: (r[OBSERVED].casefold(), _ip_sort_key(r['IP']), _port_sort_key(r['Port'])))
    return merged


def column_number(name):
    return COLUMNS.index(name) + 1


BASE_PARENTS = [
    ('TCP', 'SBA·WKA', '전송 프로토콜. SBA(서버 IP+Port)·WKA(Port만)의 부모'),
    ('UDP', 'SBA·WKA', '전송 프로토콜. SBA(서버 IP+Port)·WKA(Port만)의 부모'),
    ('SCTP', 'SBA·WKA', '전송 프로토콜. SBA(서버 IP+Port)·WKA(Port만)의 부모'),
    ('HTTP', 'SBA·URL·CHILD', 'SBA(서버 IP+Port의 HTTP)·URL(http://)·CHILD의 부모'),
    ('HTTPS', 'SBA·URL·CHILD', 'SBA(서버 IP+Port의 HTTPS)·URL(https://)·CHILD의 부모'),
]
PARENT_SHEET = '부모 목록'
PARENT_RANGE_NAME = 'ParentList'
PARENT_COLUMNS = ['ParentApplication (ShortName)', '쓰는 유형', 'TypeCode', 'LongName', 'ApplicationType',
                  '상위 부모', 'ApplicationPort', 'AdditionalPort', 'ApplicationGroup', 'IsActive',
                  '등록된 하위 앱 수', '등록된 하위 앱 (최대 5개)', '설명']
CHILD_SAMPLE = 5


def find_inventory(root):
    """run 폴더(inventory.xlsx) 또는 단계별 날짜 폴더(00_inventory/Netscout_Inventory_*.xlsx 최신)의 Inventory Excel."""
    if not root:
        return None
    root = Path(root)
    if (root / 'inventory.xlsx').is_file():
        return root / 'inventory.xlsx'
    files = sorted((root / '00_inventory').glob('Netscout_Inventory_*.xlsx'), key=lambda f: f.stat().st_mtime)
    return files[-1] if files else None


def read_inventory_apps(inventory):
    """Inventory의 Application_List 전체를 {열 이름: 값} 목록으로 읽는다. 없거나 못 읽으면 []."""
    if not inventory:
        return []
    try:
        wb = load_workbook(inventory, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 - 목록이 없어도 검토 Excel은 만든다
        return []
    try:
        if 'Application_List' not in wb.sheetnames:
            return []
        rows = wb['Application_List'].iter_rows(values_only=True)
        head = [text(v) for v in next(rows, [])]
        if 'ApplicationShortName' not in head:
            return []
        apps = []
        for r in rows:
            app = {h: text(v) for h, v in zip(head, r) if h}
            if app.get('ApplicationShortName'):
                apps.append(app)
        return apps
    finally:
        wb.close()


def short_name_lookup(apps):
    """관측 값(TypeCode, 또는 이름 자체)을 ApplicationShortName으로 바꾸는 표. 키는 대문자.

    TypeCode를 먼저 넣고, 이름·LongName은 TypeCode와 겹치지 않을 때만 넣는다 (v8_core.application_lookup과 같은 순서).
    """
    lookup = {}
    for field in ('ApplicationTypeCode', 'ApplicationShortName', 'ApplicationLongName'):
        for app in apps:
            key = app.get(field, '').upper()
            if key:
                lookup.setdefault(key, app['ApplicationShortName'])
    return lookup


def parent_rows(apps):
    """부모 목록 시트의 행: 기본 부모 5개 + inventory의 Well Known App (CHILD 부모 후보), 등록 상태 포함."""
    by_name = {a['ApplicationShortName'].casefold(): a for a in apps}
    children = {}
    for app in apps:
        parent = app.get('ParentApplication', '')
        if parent:
            # 상위 부모 칸이 이름이 아니라 TypeCode로 올 수도 있어 둘 다 묶는다
            children.setdefault(parent.casefold(), []).append(app['ApplicationShortName'])
    def details(name):
        app = by_name.get(name.casefold(), {})
        code = app.get('ApplicationTypeCode', '')
        kids = sorted(set(children.get(name.casefold(), []) + (children.get(code.casefold(), []) if code else [])),
                      key=str.casefold)
        return app, code, kids
    rows = []
    for name, usage, note in BASE_PARENTS:
        app, code, kids = details(name)
        rows.append([name, usage, code, app.get('ApplicationLongName', ''), app.get('ApplicationType', ''),
                     app.get('ParentApplication', ''), app.get('ApplicationPort', ''), app.get('AdditionalPort', ''),
                     app.get('ApplicationGroup', ''), app.get('IsActive', ''), len(kids),
                     ', '.join(kids[:CHILD_SAMPLE]) + (' …' if len(kids) > CHILD_SAMPLE else ''), '기본 부모. ' + note])
    base = {b for b, _, _ in BASE_PARENTS} | {'IP'}
    wka = sorted((a for a in apps if a.get('ApplicationType') == 'Well Known Apps'
                  and a['ApplicationShortName'].upper() not in base), key=lambda a: a['ApplicationShortName'].casefold())
    for app in wka:
        name = app['ApplicationShortName']
        _, code, kids = details(name)
        notes = ['CHILD 부모 후보 (NETSCOUT의 Well Known App)']
        if app.get('ApplicationPort'):
            notes.append(f"기본 포트 {app['ApplicationPort']}로 분류 중")
        if app.get('IsActive', '').lower() == 'false':
            notes.append('비활성(IsActive=false): 부모로 쓰기 전에 확인')
        rows.append([name, 'CHILD', code, app.get('ApplicationLongName', ''), app.get('ApplicationType', ''),
                     app.get('ParentApplication', ''), app.get('ApplicationPort', ''), app.get('AdditionalPort', ''),
                     app.get('ApplicationGroup', ''), app.get('IsActive', ''), len(kids),
                     ', '.join(kids[:CHILD_SAMPLE]) + (' …' if len(kids) > CHILD_SAMPLE else ''), '. '.join(notes)])
    return rows


HEADER_INPUT = Style(bold=True, color='FFFFFF', fill='16324F', wrap=True, valign='Center')
HEADER_INFO = Style(bold=True, color='FFFFFF', fill='5B6770', wrap=True, valign='Center')
HEADER_EXTRA = Style(bold=True, color='FFFFFF', fill='9AA5AE', wrap=True, valign='Center')
INPUT_CELL = Style(fill='FFF2CC')
WRAP_TOP = Style(wrap=True, valign='Top')
BOLD_TOP = Style(bold=True, wrap=True, valign='Top')
BASE_ROW = Style(fill='EAF1F8')


def build_parent_sheet(rows):
    sheet = Sheet(PARENT_SHEET)
    sheet.append(PARENT_COLUMNS)
    for row in rows:
        sheet.append(row)
    sheet.style_range(1, 1, 1, len(PARENT_COLUMNS), HEADER_INPUT)
    sheet.style_range(2, 1, 1 + len(BASE_PARENTS), len(PARENT_COLUMNS), BASE_ROW)
    sheet.text_cols = set(range(1, len(PARENT_COLUMNS) + 1)) - {11}
    sheet.row_heights[1] = 30
    sheet.freeze = (1, 1)
    sheet.autofilter = (1, 1, max(2, len(rows) + 1), len(PARENT_COLUMNS))
    for col, width in enumerate((26, 11, 14, 26, 16, 14, 14, 14, 16, 9, 9, 34, 48), 1):
        sheet.widths[col] = width
    return sheet


def write_review(rows, output, parents=None):
    """등록 검토 파일(XML 스프레드시트 2003)을 쓴다: 입력 칸 → 참고 칸 → (숨긴) 선택 칸·출처 칸, 부모 목록·안내 시트.

    parents: parent_rows()의 결과. 없으면 부모 목록 시트 없이 기본 5개만 드롭다운에 넣는다.
    """
    output = Path(output)
    dest = Sheet('Registration')
    dest.append(COLUMNS)
    for values in rows:
        dest.append([values.get(k, '') for k in COLUMNS])
    # 외부 값은 숫자·수식으로 바뀌지 않게 모두 문자열로 쓴다
    dest.text_cols = set(range(1, len(COLUMNS) + 1))
    last = max(2, len(dest.rows))
    dest.freeze = (1, 2)
    dest.autofilter = (1, 1, last, len(COLUMNS))

    # 머리글: 입력 칸은 진한 파랑, 참고 칸은 회색, 선택·출처 칸은 연한 회색 + 설명 메모
    for index, name in enumerate(COLUMNS, 1):
        dest.styles[(1, index)] = HEADER_INPUT if name in INPUT_COLUMNS else HEADER_INFO if name in INFO_COLUMNS else HEADER_EXTRA
        if name in HELP:
            dest.comments[(1, index)] = HELP[name]
    dest.row_heights[1] = 30
    widths = {'Register': 9, 'ApplicationName': 22, 'RegistrationType': 18, 'ParentApplication': 19, 'Protocol': 10,
              'IP': 17, 'Port': 10, 'Description': 22, 'Hostname': 26, OBSERVED: 22, OBSERVED_NAME: 22, 'Review': 36}
    for index, name in enumerate(COLUMNS, 1):
        dest.widths[index] = widths.get(name, 16)

    # 입력 칸 노란색
    dest.style_range(2, 1, last, len(INPUT_COLUMNS), INPUT_CELL)

    # 목록: Register, RegistrationType, Protocol은 목록 값만 / ParentApplication은 목록 + 직접 입력
    parent_list = PARENT_RANGE_NAME if parents else '"' + ','.join(n for n, _, _ in BASE_PARENTS) + '"'
    for name, value, strict in [('Register', '"Y,N"', True), ('RegistrationType', '"SBA,WKA,CHILD,URL"', True),
                                ('Protocol', '"TCP,UDP,SCTP"', True), ('ParentApplication', parent_list, False)]:
        col = column_number(name)
        dest.validations.append({'range': r1c1(2, col, last, col), 'value': value, 'strict': strict})

    # Register=Y인데 필요한 칸이 비면 빨간색 (유형별 필수 칸). 수식은 R1C1 (RC3 = 같은 행 3열)
    reg, typ = f'RC{column_number("Register")}', f'RC{column_number("RegistrationType")}'
    rules = {'ApplicationName': 'TRUE', 'RegistrationType': 'TRUE', 'ParentApplication': 'TRUE',
             'IP': f'OR({typ}="SBA",{typ}="CHILD")',
             'Port': f'OR({typ}="SBA",{typ}="WKA")', 'URLAddress': f'{typ}="URL"'}
    for name, condition in rules.items():
        col = column_number(name)
        dest.conditions.append({'range': r1c1(2, col, last, col), 'fill': 'F4B6B6',
                                'formula': f'AND(UPPER({reg})="Y",{condition},LEN(TRIM(RC))=0)'})
    # Register=Y 행은 IP 칸을 초록색으로 표시해 선택한 행이 눈에 띄게
    ip_col = column_number('IP')
    dest.conditions.append({'range': r1c1(2, ip_col, last, ip_col), 'fill': 'C6EFCE',
                            'formula': f'AND(UPPER({reg})="Y",LEN(TRIM(RC))>0)'})

    # 선택 칸과 출처 칸은 숨겨 둔다 (지우지 않음. 이 형식은 열 그룹(+)을 저장하지 못함)
    for names in (OPTIONAL_COLUMNS, SOURCE_COLUMNS):
        dest.hidden_cols |= {column_number(n) for n in names}
    dest.landscape_fit_width = True

    sheets, defined = [dest], {}
    if parents:
        sheets.append(build_parent_sheet(parents))
        defined[PARENT_RANGE_NAME] = f'={quote_sheet(PARENT_SHEET)}!{r1c1(2, 1, len(parents) + 1, 1)}'

    guide = Sheet('안내')
    for number, line in enumerate(GUIDE_ROWS, 1):
        guide.append(line)
        if line and str(line[0]).startswith('■'):
            guide.styles[(number, 1)] = BOLD_TOP
        elif len(line) == 2:
            # 설명 문장은 B~F를 합쳐 한 줄로 넓게 쓴다 (합친 칸은 높이가 자동으로 늘지 않으므로 직접 지정)
            guide.merges[(number, 2)] = 4
            guide.styles[(number, 1)] = BOLD_TOP
            guide.styles[(number, 2)] = WRAP_TOP
            guide.row_heights[number] = 15 * max(1, -(-len(str(line[1])) // 75))
        else:
            for col in range(1, len(line) + 1):
                guide.styles[(number, col)] = WRAP_TOP
    guide.style_range(1, 1, 1, 6, HEADER_INPUT)
    guide.text_cols = set(range(1, 7))
    for col, width in enumerate((18, 16, 16, 20, 22, 60), 1):
        guide.widths[col] = width
    guide.landscape_fit_width = True
    sheets.append(guide)

    write_workbook(output, sheets, defined)


def safe_part(value):
    """파일 이름에 쓸 수 없는 문자를 `_`로 바꾼다 (pipeline 폴더 이름 규칙과 같음)."""
    value = str(value or '').strip()
    for char in '\\/:*?"<>|':
        value = value.replace(char, '_')
    return value.replace(' ', '_') or 'unknown'


def layout_root(app_dir):
    """`<root>/_by_app/<APP>` 또는 `<root>/05_hostname/<APP>`이면 (root, 종류)를 돌려준다."""
    app_dir = Path(app_dir)
    if app_dir.parent.name == '_by_app':
        return app_dir.parent.parent, 'pipeline'
    if app_dir.parent.name == '05_hostname':
        return app_dir.parent.parent, 'steps'
    return None, None


def interface_pairs(root, kind, app_folders):
    """Detail을 조회한 (Device, Interface) 목록. pipeline은 detail_targets.yaml, 단계별은 02_targets/detail_targets*.yaml."""
    files = [root / 'detail_targets.yaml'] if kind == 'pipeline' else sorted((root / '02_targets').glob('detail_targets*.yaml'))
    pairs = set()
    for path in files:
        if not path.is_file():
            continue
        try:
            data = yaml.safe_load(path.read_text(encoding='utf-8')) or {}
        except (OSError, yaml.YAMLError):
            continue
        for target in data.get('targets') or []:
            if not isinstance(target, dict) or target.get('enabled') is False:
                continue
            if safe_part(target.get('application')) in app_folders and target.get('device') and target.get('interface'):
                pairs.add((str(target['device']), str(target['interface'])))
    return sorted(pairs)


def auto_output(root, kind, app_folders):
    """등록 검토 Excel 기본 이름: registration_review_<Device>_<Interface>_<Application>.xlsx.

    Interface가 여러 개면 `MULTI_<N>if`, Application이 여러 개면 `<N>apps`로 줄인다.
    같은 이름이 있으면 `_2`, `_3`을 붙여 기존 파일(사람이 고친 내용)을 덮어쓰지 않는다.
    """
    parts = ['registration_review']
    pairs = interface_pairs(root, kind, app_folders)
    if len(pairs) == 1:
        parts += [safe_part(pairs[0][0]), safe_part(pairs[0][1])]
    elif pairs:
        parts.append(f'MULTI_{len(pairs)}if')
    apps = sorted(app_folders, key=str.casefold)
    parts.append(apps[0] if len(apps) == 1 else f'{len(apps)}apps')
    stem = '_'.join(parts)
    output, n = root / f'{stem}.xml', 2
    while output.exists():
        output, n = root / f'{stem}_{n}.xml', n + 1
    return output


def check_output(output, sources):
    if any(Path(s).resolve() == output.resolve() for s in sources):
        raise ValueError('Input and output must be different files')
    if output.exists():
        raise ValueError('Output already exists; use a new path to preserve manual edits')
    if output.suffix.lower() == '.xlsx':
        raise ValueError('Output must be .xml (Excel XML Spreadsheet 2003); .xlsx gets DRM-encrypted when saved')


def convert(source, output=None, sheet=None, protocol=None):
    """Hostname 결과 Excel 하나 → 등록 검토 Excel.

    output을 생략하면: 입력이 run 폴더의 `_by_app/<APP>/`(또는 날짜 폴더의 `05_hostname/<APP>/`) 아래면
    그 폴더에 Device/Interface/Application 이름을 붙여 저장하고, 아니면 registration.xlsx.
    """
    source = Path(source)
    if output:
        output = Path(output)
    else:
        root, kind = layout_root(source.parent)
        output = auto_output(root, kind, {source.parent.name}) if root else Path('registration.xml')
    check_output(output, [source])
    found_rows, skipped, sheet = read_source(source, sheet, protocol)
    root, _ = layout_root(source.parent)
    apps = read_inventory_apps(find_inventory(root))
    rows = merge_rows(found_rows, short_name_lookup(apps))
    parents = parent_rows(apps) if apps else []
    write_review(rows, output, parents)
    return {'written': len(rows), 'found_rows': len(found_rows), 'skipped_no_hostname': skipped, 'sheet': sheet,
            'parent_candidates': max(0, len(parents) - len(BASE_PARENTS)), 'inventory_apps': len(apps),
            'output': str(output)}


def convert_run(run_dir, output=None, sheet=None, protocol=None):
    """run 폴더의 Application별 Hostname 결과를 모두 모아 등록 검토 Excel 하나로 만든다."""
    run_dir = Path(run_dir)
    sources = find_run_hostname_files(run_dir)
    if output:
        output = Path(output)
    else:
        kind = 'pipeline' if sources[0].parent.parent.name == '_by_app' else 'steps'
        output = auto_output(run_dir, kind, {path.parent.name for path in sources})
    check_output(output, sources)
    rows, files = [], []
    total_skipped = 0
    for path in sources:
        label = f'{path.parent.name}/{path.name}'
        file_rows, skipped, used_sheet = read_source(path, sheet, protocol, label)
        rows.extend(file_rows)
        total_skipped += skipped
        files.append({'file': str(path), 'sheet': used_sheet, 'written': len(file_rows), 'skipped_no_hostname': skipped})
    apps = read_inventory_apps(find_inventory(run_dir))
    merged = merge_rows(rows, short_name_lookup(apps))
    parents = parent_rows(apps) if apps else []
    write_review(merged, output, parents)
    return {'written': len(merged), 'found_rows': len(rows), 'skipped_no_hostname': total_skipped, 'files': files,
            'parent_candidates': max(0, len(parents) - len(BASE_PARENTS)), 'inventory_apps': len(apps),
            'output': str(output)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument('--input', help='Hostname lookup result .xlsx (one file)')
    source.add_argument('--run-dir', help='Run folder (output/YYYYMMDD/run_HHMMSS or output/YYYYMMDD). '
                        'Reads the latest hostname*.xlsx of every _by_app/<APP>/ (or 05_hostname/<APP>/) into one review Excel')
    parser.add_argument('--output', help='Must end in .xml (Excel XML Spreadsheet 2003). Default: '
                        'registration_review_<Device>_<Interface>_<Application>.xml in the run folder '
                        '(MULTI_<N>if / <N>apps when several); registration.xml if --input is outside a run folder')
    parser.add_argument('--sheet', help='Required when more than one matching sheet exists (applied to every file)')
    parser.add_argument('--protocol', choices=['TCP', 'UDP'], help='Set only if ALL selected source records use this transport')
    args = parser.parse_args()
    if args.run_dir:
        summary = convert_run(args.run_dir, args.output, args.sheet, args.protocol)
        empty = [item for item in summary['files'] if not item['written']]
        for item in summary['files']:
            if item['written']:
                print(f"{item['written']:>5} rows  {item['file']}")
        if empty:
            print(f"    0 rows  {len(empty)} apps (Hostname 없음)")
        if not summary['inventory_apps']:
            print('    (inventory.xlsx를 찾지 못해 관측 ShortName은 비우고, ParentApplication 목록은 TCP·UDP·SCTP·HTTP·HTTPS만 넣었습니다)')
        print(f"Total {summary['written']} rows (Hostname found={summary['found_rows']}, same IP:Port merged; "
              f"skipped_no_hostname={summary['skipped_no_hostname']}) -> {summary['output']}")
    else:
        print(convert(args.input, args.output, args.sheet, args.protocol))

if __name__ == '__main__':
    try:
        main()
    except Exception as exc:
        print(f'ERROR: {exc}', file=sys.stderr)
        raise SystemExit(1) from None
