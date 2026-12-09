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
import re
import yaml
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from registration_rules import HEADERS, text

EXTRA = ['Application', 'Hostname', 'Found', 'Site', 'Source URL', 'Error', 'Source Sheet', 'Source Row', 'Review']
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
    """Hostname 결과 Excel 하나에서 등록 검토 행을 만든다. 반환: (rows, skipped, sheet)."""
    wb = load_workbook(source, read_only=True, data_only=False)
    try:
        eligible = []
        for s in wb.worksheets:
            headers = [header(c.value) for c in next(s.iter_rows(), [])]
            if {'IP', 'Port', 'Hostname'} <= set(headers):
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
            transport = d.get('Protocol', '').upper()
            review = []
            if protocol:
                transport = protocol
            if transport not in ('TCP', 'UDP'):
                transport = ''
                review.append('Protocol 직접 입력 필요')
            found = d.get('Found', '')
            if found.casefold() in ('false', 'n', 'no', '0'):
                review.append('Hostname이 있지만 Found가 실패 상태')
            if d.get('Error'):
                review.append('조회 Error 확인 필요')
            if not d.get('IP') or not d.get('Port'):
                review.append('IP 또는 Port 누락')
            if d.get('Port') == '0':
                review.append('Port 0: 실제 포트 입력 필요')
            # Keep every source row/site result for review; registration reader deduplicates rules.
            rows.append({'Register':'N', 'Protocol':transport, 'IP':d.get('IP',''), 'Port':d.get('Port',''),
                         'Application':d.get('Application',''), 'Hostname':host, 'Found':found, 'Site':d.get('Site',''),
                         'Source URL':d.get('Source URL',''), 'Error':d.get('Error',''), 'Source Sheet':source_sheet,
                         'Source Row':row_number, 'Review':'; '.join(review + ['RegistrationType 및 ParentApplication 직접 입력 필요'])})
        return rows, skipped, sheet
    finally:
        wb.close()


def write_review(rows, output):
    result = Workbook()
    dest = result.active
    dest.title = 'Registration'
    dest.append(HEADERS + EXTRA)
    for values in rows:
        dest.append([values.get(k,'') for k in HEADERS+EXTRA])
        # Treat external content as literal text, never as Excel formulas.
        for cell in dest[dest.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = 's'
    dest.freeze_panes = 'A2'
    dest.auto_filter.ref = dest.dimensions
    for cell in dest[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='16324F')
    for column in dest.columns:
        dest.column_dimensions[column[0].column_letter].width = 23
    dest.column_dimensions[dest.cell(1,len(HEADERS+EXTRA)).column_letter].width = 55
    for col, formula in [('A', '"Y,N"'), ('C', '"SBA,WKA,CHILD,URL"'), ('E', '"TCP,UDP,SCTP"')]:
        validation = DataValidation(type='list', formula1=formula, allow_blank=True)
        validation.errorTitle = '허용값 확인'
        validation.error = '목록에서 값을 선택하세요.'
        validation.showErrorMessage = True
        validation.errorStyle = 'stop'
        dest.add_data_validation(validation)
        validation.add(f'{col}2:{col}{max(2, dest.max_row)}')
    for row in dest.iter_rows(min_row=2):
        for index in (0, 1, 2, 3, 4, 7):
            row[index].fill = PatternFill('solid', fgColor='FFF2CC')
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
    rows, skipped, sheet = read_source(source, sheet, protocol)
    write_review(rows, output)
    return {'written': len(rows), 'skipped_no_hostname': skipped, 'sheet': sheet, 'output': str(output)}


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
    write_review(rows, output)
    return {'written': len(rows), 'skipped_no_hostname': total_skipped, 'files': files, 'output': str(output)}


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
        for item in summary['files']:
            print(f"{item['written']:>5} rows  {item['file']}")
        print(f"Total {summary['written']} rows (skipped_no_hostname={summary['skipped_no_hostname']}) -> {summary['output']}")
    else:
        print(convert(args.input, args.output, args.sheet, args.protocol))

if __name__ == '__main__':
    try:
        main()
    except Exception as exc:
        print(f'ERROR: {exc}', file=sys.stderr)
        raise SystemExit(1) from None
