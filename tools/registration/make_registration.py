"""Convert hostname lookup Excel to registration Excel; never calls an API.
Python 3.10+, openpyxl. No application names are generated.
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
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from registration_rules import HEADERS, text

# 검토 Excel 열 배치. 등록 도구(registration_rules.read_excel)는 열 이름으로 읽으므로 순서는 자유롭다.
OBSERVED = '관측 Application'
INPUT_COLUMNS = ['Register', 'ApplicationName', 'RegistrationType', 'ParentApplication', 'Protocol', 'IP', 'Port']
INFO_COLUMNS = ['Hostname', OBSERVED, 'Review', 'Description']
OPTIONAL_COLUMNS = [h for h in HEADERS if h not in INPUT_COLUMNS and h != 'Description']
SOURCE_COLUMNS = ['Found', 'Site', 'Source URL', 'Error', 'Source']
COLUMNS = INPUT_COLUMNS + INFO_COLUMNS + OPTIONAL_COLUMNS + SOURCE_COLUMNS
EXTRA = INFO_COLUMNS[:-1] + SOURCE_COLUMNS  # 등록에 쓰지 않는 참고 칸 (registration_rules.META와 맞춤)

HELP = {
    'Register': '등록할 행은 Y. N이나 빈 칸은 무시합니다.',
    'ApplicationName': '등록할 이름 (최대 32자, ` ~ ! @ # $ % ^ & * + = | \\ " \' < > ? 불가). 같은 이름의 행은 IP만 합쳐 하나로 등록되고, 나머지 칸은 같아야 합니다.',
    'RegistrationType': 'SBA: 서버 IP+Port / WKA: Port만 / CHILD: 기존 앱 아래 Host / URL',
    'ParentApplication': 'SBA·WKA: TCP·UDP·SCTP / CHILD: NETSCOUT에 있는 Well Known App(예: HTTPS, FTP) / URL: HTTP·HTTPS. 목록은 부모 목록 시트(run 폴더 inventory 기준). 직접 입력도 가능',
    'Protocol': '비워도 됩니다. SBA·WKA는 ParentApplication(TCP·UDP·SCTP) 값이 자동으로 쓰입니다. 넣으면 부모와 같아야 합니다. CHILD·URL은 쓰지 않습니다.',
    'IP': 'SBA·CHILD 필수, WKA는 비움. 여러 개는 쉼표. CIDR 가능 (10.1.1.0/24)',
    'Port': 'SBA·WKA 필수, URL은 비움. 443 / 8080-8090 / 443,8443. 0은 실제 포트로 고침',
    'Hostname': '사내 조회 사이트에서 찾은 Hostname (참고)',
    OBSERVED: '이 IP:Port가 관측된 Application. 같은 IP:Port는 한 행으로 합쳐짐 (참고)',
    'Review': '확인할 점. 비어 있으면 특이사항 없음',
    'Description': '선택. NETSCOUT의 설명(ApplicationLongName). URL 유형은 비움',
}

GUIDE_ROWS = [
    ['항목', 'SBA', 'WKA', 'CHILD', 'URL', '설명'],
    ['RegistrationType', 'SBA', 'WKA', 'CHILD', 'URL', 'SBA: 서버 IP+Port로 분류 / WKA: Port만 / CHILD: 기존 앱 아래 Host 주소 / URL'],
    ['ParentApplication', 'TCP·UDP·SCTP', 'TCP·UDP·SCTP', 'Well Known App (예: HTTPS, FTP)', 'HTTP·HTTPS', 'CHILD 부모는 NETSCOUT에 있는 Well Known App이어야 함 (SBA·URL 앱 아래는 불가). 부모 목록 시트 참고'],
    ['Protocol', '비워도 됨', '비워도 됨', '쓰지 않음', '쓰지 않음', 'API에는 이 칸이 없고 부모로 정해짐. 비우면 부모 값이 자동으로 쓰이고, 넣으면 부모와 같아야 함'],
    ['IP', '필수', '비움', '필수', '선택 (IPv4는 단일 IP)', '여러 개는 쉼표. CIDR은 네트워크 주소로 (10.1.1.0/24)'],
    ['Port', '필수', '필수 (1개)', '선택', '비움', '443, 8080-8090, 443,8443 (1~65535)'],
    ['URLAddress', '', '', '', '필수', '부모와 같은 scheme (https://...)'],
    [],
    ['■ 입력 순서'],
    ['1', '등록할 행의 Register를 Y로 바꿉니다.'],
    ['2', 'ApplicationName, RegistrationType, ParentApplication을 채웁니다(Protocol은 비워도 됨). 빨간 칸은 아직 비어 있는 필수 칸입니다.'],
    ['3', '검토본은 그대로 두고 승인본을 새 이름으로 저장합니다. 예: validation_runs/registration_approved_YYYYMMDD.xlsx'],
    ['4', 'netscout_sync.py로 계획을 확인한 뒤(--apply 없이), 승인 후 --apply로 적용합니다.'],
    [],
    ['■ 주의'],
    ['같은 이름', '같은 ApplicationName의 행은 IP만 합쳐 Application 하나가 됩니다. Port를 포함한 나머지 칸은 모든 행이 같아야 합니다.'],
    ['IP × Port', 'SBA에 IP와 Port를 여러 개 넣으면 모든 IP × 모든 Port 조합이 이 Application으로 분류됩니다. 서버마다 포트가 다르면 이름을 나눠 등록합니다.'],
    ['합쳐진 행', '같은 IP:Port가 여러 Application·사이트에서 나오면 한 행으로 합쳐 관측 Application에 함께 적었습니다. IP만 같고 Port가 다르면 합치지 않습니다.'],
    ['선택 칸', 'ClientAddresses, Logged 등 선택 칸은 접혀 있습니다. 표 위쪽의 + 를 누르면 펼쳐집니다. 열을 지워도 되지만 새 열을 만들어 값을 넣으면 오류가 납니다.'],
    ['Port 0', 'Port 0은 알 수 없는 포트입니다. 실제 포트로 고쳐야 등록할 수 있습니다.'],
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
    """Hostname 결과 Excel 하나에서 Hostname을 찾은 행을 읽는다. 반환: (rows, skipped, sheet)."""
    wb = load_workbook(source, read_only=True, data_only=False)
    try:
        eligible = []
        for s in wb.worksheets:
            headers = [header(c.value) for c in next(s.iter_rows(), [])]
            if {'IP', 'Port', 'Hostname'} <= set(headers) and 'Register' not in headers:
                eligible.append(s.title)
        where = f'{label}: ' if label else ''
        if sheet:
            if sheet not in eligible:
                raise ValueError(f'{where}Selected sheet must contain IP, Port and Hostname headers in row 1')
        elif len(eligible) == 1:
            sheet = eligible[0]
        else:
            raise ValueError(f'{where}Specify --sheet; eligible sheets: ' + ', '.join(eligible))
        iterator = wb[sheet].iter_rows()
        headers = [header(c.value) for c in next(iterator)]
        if len(set(headers)) != len(headers):
            raise ValueError(f'{where}Duplicate or aliased duplicate headers')
        rows, skipped = [], 0
        source_sheet = f'{label}:{sheet}' if label else sheet
        for row_number, cells in enumerate(iterator, 2):
            d = dict(zip(headers, [text(c.value) for c in cells]))
            host = d.get('Hostname', '')
            if not host or host.casefold() in SKIP_HOSTNAMES:
                skipped += 1
                continue
            # Formula-backed lookup outputs must be exported as values first.
            if any(c.data_type == 'f' for c in cells):
                raise ValueError(f'{where}Row {row_number}: formulas found; provide a values-only lookup export')
            transport = (protocol or d.get('Protocol', '')).upper()
            rows.append({'IP': d.get('IP', ''), 'Port': d.get('Port', ''),
                         'Protocol': transport if transport in ('TCP', 'UDP') else '',
                         'Application': d.get('Application', ''), 'Hostname': host, 'Found': d.get('Found', ''),
                         'Site': d.get('Site', ''), 'Source URL': d.get('Source URL', ''), 'Error': d.get('Error', ''),
                         'Source': f'{source_sheet}!{row_number}'})
        return rows, skipped, sheet
    finally:
        wb.close()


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


def merge_rows(rows):
    """같은 IP:Port 행을 한 행으로 합친다. IP만 같고 Port가 다르면 합치지 않는다(IP×Port 조합 방지)."""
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
            'Hostname': ', '.join(hosts), OBSERVED: ', '.join(apps), 'Review': '; '.join(review),
            'Found': ', '.join(found), 'Site': ', '.join(_unique(r['Site'] for r in items)),
            'Source URL': '\n'.join(_unique(r['Source URL'] for r in items)), 'Error': '; '.join(errors),
            'Source': '; '.join(r['Source'] for r in items),
        })
    merged.sort(key=lambda r: (r[OBSERVED].casefold(), _ip_sort_key(r['IP']), _port_sort_key(r['Port'])))
    return merged


def column_letter(name):
    return get_column_letter(COLUMNS.index(name) + 1)


BASE_PARENTS = [('TCP', 'SBA·WKA'), ('UDP', 'SBA·WKA'), ('SCTP', 'SBA·WKA'), ('HTTP', 'URL·CHILD'), ('HTTPS', 'URL·CHILD')]
PARENT_SHEET = '부모 목록'


def find_inventory(root):
    """run 폴더(inventory.xlsx) 또는 단계별 날짜 폴더(00_inventory/Netscout_Inventory_*.xlsx 최신)의 Inventory Excel."""
    if not root:
        return None
    root = Path(root)
    if (root / 'inventory.xlsx').is_file():
        return root / 'inventory.xlsx'
    files = sorted((root / '00_inventory').glob('Netscout_Inventory_*.xlsx'), key=lambda f: f.stat().st_mtime)
    return files[-1] if files else None


def read_parent_candidates(inventory):
    """Inventory의 Application_List에서 CHILD 부모가 될 수 있는 Well Known App 이름을 읽는다."""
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
        if 'ApplicationShortName' not in head or 'ApplicationType' not in head:
            return []
        name_i, type_i = head.index('ApplicationShortName'), head.index('ApplicationType')
        names = {text(r[name_i]) for r in rows
                 if len(r) > max(name_i, type_i) and text(r[type_i]) == 'Well Known Apps' and text(r[name_i])}
        base = {b for b, _ in BASE_PARENTS} | {'IP'}
        return sorted((n for n in names if n.upper() not in base), key=str.casefold)
    finally:
        wb.close()


def parent_list_formula(parents):
    if not parents:
        return '"' + ','.join(name for name, _ in BASE_PARENTS) + '"'
    return f"'{PARENT_SHEET}'!$A$2:$A${len(BASE_PARENTS) + len(parents) + 1}"


def write_parent_sheet(workbook, parents):
    if not parents:
        return
    sheet = workbook.create_sheet(PARENT_SHEET)
    sheet.append(['ParentApplication', '쓰는 유형', '설명'])
    for name, usage in BASE_PARENTS:
        sheet.append([name, usage, '기본 부모'])
    for name in parents:
        sheet.append([name, 'CHILD', 'NETSCOUT에 있는 Well Known App (inventory 기준)'])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='16324F')
    sheet.freeze_panes = 'A2'
    sheet.auto_filter.ref = sheet.dimensions
    for col, width in zip('ABC', (28, 14, 44)):
        sheet.column_dimensions[col].width = width


def write_review(rows, output, parents=None):
    """등록 검토 Excel을 쓴다: 입력 칸 → 참고 칸 → (접힌) 선택 칸·출처 칸, 그리고 안내 시트."""
    result = Workbook()
    dest = result.active
    dest.title = 'Registration'
    dest.append(COLUMNS)
    for values in rows:
        dest.append([values.get(k, '') for k in COLUMNS])
        # Treat external content as literal text, never as Excel formulas.
        for cell in dest[dest.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = 's'
    last = max(2, dest.max_row)
    dest.freeze_panes = 'C2'
    dest.auto_filter.ref = f'A1:{get_column_letter(len(COLUMNS))}{last}'

    # 머리글: 입력 칸은 진한 파랑, 참고 칸은 회색, 선택·출처 칸은 연한 회색 + 설명 메모
    for index, name in enumerate(COLUMNS, 1):
        cell = dest.cell(1, index)
        group_color = '16324F' if name in INPUT_COLUMNS else '5B6770' if name in INFO_COLUMNS else '9AA5AE'
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor=group_color)
        cell.alignment = Alignment(vertical='center', wrap_text=True)
        if name in HELP:
            cell.comment = Comment(HELP[name], 'make_registration')
            cell.comment.width, cell.comment.height = 320, 120
    dest.row_dimensions[1].height = 30
    widths = {'Register': 9, 'ApplicationName': 22, 'RegistrationType': 18, 'ParentApplication': 19, 'Protocol': 10,
              'IP': 17, 'Port': 10, 'Description': 22, 'Hostname': 26, OBSERVED: 24, 'Review': 36}
    for index, name in enumerate(COLUMNS, 1):
        dest.column_dimensions[get_column_letter(index)].width = widths.get(name, 16)

    # 입력 칸 노란색
    yellow = PatternFill('solid', fgColor='FFF2CC')
    for row in dest.iter_rows(min_row=2, max_col=len(INPUT_COLUMNS)):
        for cell in row:
            cell.fill = yellow

    # 목록: Register, RegistrationType, Protocol은 목록 값만 / ParentApplication은 목록 + 직접 입력
    for name, formula, strict in [('Register', '"Y,N"', True), ('RegistrationType', '"SBA,WKA,CHILD,URL"', True),
                                  ('Protocol', '"TCP,UDP,SCTP"', True),
                                  ('ParentApplication', parent_list_formula(parents), False)]:
        validation = DataValidation(type='list', formula1=formula, allow_blank=True)
        validation.showErrorMessage = strict
        if strict:
            validation.errorTitle = '허용값 확인'
            validation.error = '목록에서 값을 선택하세요.'
            validation.errorStyle = 'stop'
        dest.add_data_validation(validation)
        col = column_letter(name)
        validation.add(f'{col}2:{col}{last}')

    # Register=Y인데 필요한 칸이 비면 빨간색 (유형별 필수 칸)
    red = PatternFill('solid', fgColor='F4B6B6')
    reg, typ = f'${column_letter("Register")}2', f'${column_letter("RegistrationType")}2'
    rules = {'ApplicationName': 'TRUE', 'RegistrationType': 'TRUE', 'ParentApplication': 'TRUE',
             'IP': f'OR({typ}="SBA",{typ}="CHILD")',
             'Port': f'OR({typ}="SBA",{typ}="WKA")', 'URLAddress': f'{typ}="URL"'}
    for name, condition in rules.items():
        col = column_letter(name)
        dest.conditional_formatting.add(
            f'{col}2:{col}{last}',
            FormulaRule(formula=[f'AND(UPPER({reg})="Y",{condition},LEN(TRIM({col}2))=0)'], fill=red))
    # Register=Y 행은 IP 칸을 초록색으로 표시해 선택한 행이 눈에 띄게
    ip_col = column_letter('IP')
    dest.conditional_formatting.add(f'{ip_col}2:{ip_col}{last}',
                                    FormulaRule(formula=[f'AND(UPPER({reg})="Y",LEN(TRIM({ip_col}2))>0)'],
                                                fill=PatternFill('solid', fgColor='C6EFCE')))

    # 선택 칸과 출처 칸은 접어 둔다 (지우지 않음. Excel 위쪽의 + 를 누르면 펼쳐짐)
    for names in (OPTIONAL_COLUMNS, SOURCE_COLUMNS):
        dest.column_dimensions.group(column_letter(names[0]), column_letter(names[-1]), hidden=True, outline_level=1)
    dest.sheet_properties.outlinePr.summaryRight = False

    # 인쇄·PDF: 가로, 폭 1페이지
    dest.page_setup.orientation = 'landscape'
    dest.page_setup.fitToWidth, dest.page_setup.fitToHeight = 1, 0
    dest.sheet_properties.pageSetUpPr.fitToPage = True

    write_parent_sheet(result, parents)

    guide = result.create_sheet('안내')
    for line in GUIDE_ROWS:
        guide.append(line)
    for cell in guide[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='16324F')
    for col, width in zip('ABCDEF', (18, 16, 16, 20, 22, 60)):
        guide.column_dimensions[col].width = width
    for number, line in enumerate(GUIDE_ROWS, 1):
        for cell in guide[number]:
            cell.alignment = Alignment(vertical='top', wrap_text=True)
        if line and str(line[0]).startswith('■'):
            guide.cell(number, 1).font = Font(bold=True)
        elif len(line) == 2:
            # 설명 문장은 B~F를 합쳐 한 줄로 넓게 쓴다 (합친 칸은 높이가 자동으로 늘지 않으므로 직접 지정)
            guide.merge_cells(start_row=number, start_column=2, end_row=number, end_column=6)
            guide.row_dimensions[number].height = 15 * max(1, -(-len(str(line[1])) // 75))
    guide.page_setup.orientation = 'landscape'
    guide.page_setup.fitToWidth, guide.page_setup.fitToHeight = 1, 0
    guide.sheet_properties.pageSetUpPr.fitToPage = True

    output.parent.mkdir(parents=True, exist_ok=True)
    result.save(output)
    result.close()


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
    output, n = root / f'{stem}.xlsx', 2
    while output.exists():
        output, n = root / f'{stem}_{n}.xlsx', n + 1
    return output


def check_output(output, sources):
    if any(Path(s).resolve() == output.resolve() for s in sources):
        raise ValueError('Input and output must be different files')
    if output.exists():
        raise ValueError('Output already exists; use a new path to preserve manual edits')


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
        output = auto_output(root, kind, {source.parent.name}) if root else Path('registration.xlsx')
    check_output(output, [source])
    found_rows, skipped, sheet = read_source(source, sheet, protocol)
    rows = merge_rows(found_rows)
    root, _ = layout_root(source.parent)
    parents = read_parent_candidates(find_inventory(root))
    write_review(rows, output, parents)
    return {'written': len(rows), 'found_rows': len(found_rows), 'skipped_no_hostname': skipped, 'sheet': sheet,
            'parent_candidates': len(parents), 'output': str(output)}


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
    merged = merge_rows(rows)
    parents = read_parent_candidates(find_inventory(run_dir))
    write_review(merged, output, parents)
    return {'written': len(merged), 'found_rows': len(rows), 'skipped_no_hostname': total_skipped, 'files': files,
            'parent_candidates': len(parents), 'output': str(output)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument('--input', help='Hostname lookup result .xlsx (one file)')
    source.add_argument('--run-dir', help='Run folder (output/YYYYMMDD/run_HHMMSS or output/YYYYMMDD). '
                        'Reads the latest hostname*.xlsx of every _by_app/<APP>/ (or 05_hostname/<APP>/) into one review Excel')
    parser.add_argument('--output', help='Default: registration_review_<Device>_<Interface>_<Application>.xlsx in the run folder '
                        '(MULTI_<N>if / <N>apps when several); registration.xlsx if --input is outside a run folder')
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
        if not summary['parent_candidates']:
            print('    (inventory.xlsx를 찾지 못해 ParentApplication 목록은 TCP·UDP·SCTP·HTTP·HTTPS만 넣었습니다)')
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
