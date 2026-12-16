"""XML 스프레드시트 2003 검토 파일: 만들기 → (Excel에서 고친 것처럼) 다시 읽기."""
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

HERE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(HERE))

import make_registration as mr  # noqa: E402
from registration_rules import read_excel  # noqa: E402
from spreadsheet_xml import read_tables  # noqa: E402


def _xlsx(path, header, rows, title=None):
    wb = Workbook()
    ws = wb.active
    if title:
        ws.title = title
    ws.append(header)
    for row in rows:
        ws.append(row)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


@pytest.fixture
def run_dir(tmp_path):
    run = tmp_path / 'run_000001'
    _xlsx(run / 'inventory.xlsx',
          ['ApplicationShortName', 'ApplicationLongName', 'ApplicationType', 'ApplicationTypeCode', 'ParentApplication',
           'ApplicationPort', 'AdditionalPort', 'ApplicationGroup', 'IsActive'],
          [['HTTPS', 'Secure web', 'Well Known Apps', '443', 'TCP', '443', '', 'Web', 'true'],
           ['FTP', 'File', 'Well Known Apps', '21', 'TCP', '21', '', '', 'false'],
           ['trade_web', '', 'Well Known Apps', '5001', 'HTTPS', '', '8443', '', 'true'],
           ['my_sba', '', 'Server-based Apps', '1001', 'TCP', '', '', '', 'true']],
          title='Application_List')
    head = ['IP', 'Port', 'Hostname', 'Application', 'Found', 'Site', 'Source URL', 'Error']
    _xlsx(run / '_by_app/APP_1001/hostname.xlsx', head,
          [['10.0.0.1', 443, 'srv1', '1001', 'True', 's', 'http://x/?a=1&b=<2>', ''],
           ['10.0.0.2', 8080, 'srv2', '1001', 'True', 's', '', '']])
    _xlsx(run / '_by_app/APP_9999/hostname.xlsx', head,
          [['10.0.0.1', 443, 'srv1', '9999', 'True', 's', '', ''], ['10.0.0.3', 22, '', '9999', 'False', '', '', '']])
    return run


def test_review_is_xml_with_typecode_and_shortname(run_dir):
    summary = mr.convert_run(run_dir)
    out = Path(summary['output'])
    assert out.suffix == '.xml'
    head = out.read_bytes()[:200]
    assert b'<?mso-application progid="Excel.Sheet"?>' in head
    tables = read_tables(out)
    assert list(tables) == ['Registration', '부모 목록', '안내']
    header = tables['Registration'][0][1]
    rows = [dict(zip(header, r[1])) for r in tables['Registration'][1:]]
    merged = next(r for r in rows if r['IP'] == '10.0.0.1')
    assert merged['관측 TypeCode'] == '1001, 9999'
    assert merged['관측 ShortName'] == 'my_sba, ?'   # 9999는 inventory에 없음
    assert merged['Source URL'] == 'http://x/?a=1&b=<2>'
    assert merged['Port'] == '443'


def test_parent_sheet_explains_registration(run_dir):
    out = Path(mr.convert_run(run_dir)['output'])
    sheet = read_tables(out)['부모 목록']
    header = sheet[0][1]
    rows = {r[1][0]: dict(zip(header, r[1])) for r in sheet[1:]}
    assert list(rows)[:5] == ['TCP', 'UDP', 'SCTP', 'HTTP', 'HTTPS']
    assert rows['HTTPS']['TypeCode'] == '443'
    assert rows['HTTPS']['등록된 하위 앱 수'] == '1'
    assert rows['HTTPS']['등록된 하위 앱 (최대 5개)'] == 'trade_web'
    assert rows['trade_web']['AdditionalPort'] == '8443'
    assert '비활성' in rows['FTP']['설명']
    assert 'my_sba' not in rows   # SBA는 CHILD 부모가 될 수 없음
    xml = out.read_text(encoding='utf-8')
    assert 'ss:Name="ParentList"' in xml and '<Value>ParentList</Value>' in xml


def test_no_inventory_still_works(run_dir):
    (run_dir / 'inventory.xlsx').unlink()
    out = Path(mr.convert_run(run_dir)['output'])
    tables = read_tables(out)
    assert '부모 목록' not in tables
    assert '&quot;TCP,UDP,SCTP,HTTP,HTTPS&quot;' in out.read_text(encoding='utf-8')


def test_xlsx_output_rejected(run_dir, tmp_path):
    with pytest.raises(ValueError, match='.xml'):
        mr.convert_run(run_dir, tmp_path / 'x.xlsx')


def _approve(review, approved, edits):
    """사람이 Register=Y 등을 입력한 것처럼 생성된 XML을 고친다."""
    tables = read_tables(review)
    header = tables['Registration'][0][1]
    rows = [dict(zip(header, r[1])) for r in tables['Registration'][1:]]
    for row in rows:
        row.update(edits.get(row['IP'], {}))
    mr.write_review(rows, approved, mr.parent_rows([]))


def test_generated_file_round_trips_to_read_excel(run_dir, tmp_path):
    review = Path(mr.convert_run(run_dir)['output'])
    approved = tmp_path / 'approved.xml'
    _approve(review, approved, {'10.0.0.1': {'Register': 'Y', 'ApplicationName': 'web_a', 'RegistrationType': 'SBA',
                                             'ParentApplication': 'TCP'},
                                '10.0.0.2': {'Register': 'Y', 'ApplicationName': 'web_b', 'RegistrationType': 'CHILD',
                                             'ParentApplication': 'HTTPS', 'Port': ''}})
    groups = {g['name']: g for g in read_excel(approved)}
    assert groups['web_a']['fields']['ServerAddresses'] == '10.0.0.1/32'
    assert groups['web_a']['fields']['ServerPortRange'] == '443'
    assert groups['web_b']['fields']['HostAddresses'] == '10.0.0.2/32'


EXCEL_SAVED = '''<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:html="http://www.w3.org/TR/REC-html40">
 <Worksheet ss:Name="Registration">
  <Table ss:ExpandedColumnCount="9" ss:ExpandedRowCount="5">
   <Row>
    <Cell><Data ss:Type="String">Register</Data><Comment ss:Author="a"><ss:Data xmlns="http://www.w3.org/TR/REC-html40"><B>help</B></ss:Data></Comment></Cell>
    <Cell><Data ss:Type="String">ApplicationName</Data></Cell><Cell><Data ss:Type="String">RegistrationType</Data></Cell>
    <Cell><Data ss:Type="String">ParentApplication</Data></Cell><Cell><Data ss:Type="String">Protocol</Data></Cell>
    <Cell><Data ss:Type="String">IP</Data></Cell><Cell><Data ss:Type="String">Port</Data></Cell>
    <Cell><Data ss:Type="String">Hostname</Data></Cell><Cell><Data ss:Type="String">관측 TypeCode</Data></Cell>
   </Row>
   <Row><Cell><Data ss:Type="String">N</Data></Cell><Cell ss:Index="6"><Data ss:Type="String">10.9.9.9</Data></Cell></Row>
   <Row ss:Index="4">
    <Cell><Data ss:Type="String">Y</Data></Cell><Cell><Data ss:Type="String">app_x</Data></Cell>
    <Cell><Data ss:Type="String">SBA</Data></Cell><Cell><Data ss:Type="String">TCP</Data></Cell>
    <Cell ss:Index="6"><Data ss:Type="String">10.1.1.1</Data></Cell><Cell><Data ss:Type="Number">8443</Data></Cell>
    <Cell><ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><Font>srv</Font><B>9</B></ss:Data></Cell>
    <Cell><Data ss:Type="Number">1001</Data></Cell>
   </Row>
   <Row>
    <Cell><Data ss:Type="String">Y</Data></Cell><Cell><Data ss:Type="String">app_x</Data></Cell>
    <Cell><Data ss:Type="String">SBA</Data></Cell><Cell><Data ss:Type="String">TCP</Data></Cell>
    <Cell ss:Index="6"><Data ss:Type="String">10.1.1.2</Data></Cell><Cell><Data ss:Type="Number">8443</Data></Cell>
   </Row>
  </Table>
 </Worksheet>
</Workbook>
'''


def test_reads_excel_saved_xml(tmp_path):
    path = tmp_path / 'approved.xml'
    path.write_text(EXCEL_SAVED, encoding='utf-8')
    rows = read_tables(path)['Registration']
    assert [r[0] for r in rows] == [1, 2, 4, 5]
    assert rows[2][1][7] == 'srv9'
    (group,) = read_excel(path)
    assert group['fields']['ServerAddresses'] == '10.1.1.1/32,10.1.1.2/32'
    assert group['rows'] == [4, 5]


def test_formula_rejected(tmp_path):
    path = tmp_path / 'f.xml'
    path.write_text(EXCEL_SAVED.replace('<Cell><Data ss:Type="String">app_x</Data></Cell>\n    <Cell><Data ss:Type="String">SBA</Data></Cell><Cell><Data ss:Type="String">TCP</Data></Cell>\n    <Cell ss:Index="6"><Data ss:Type="String">10.1.1.2',
                                        '<Cell ss:Formula="=B4"><Data ss:Type="String">app_x</Data></Cell>\n    <Cell><Data ss:Type="String">SBA</Data></Cell><Cell><Data ss:Type="String">TCP</Data></Cell>\n    <Cell ss:Index="6"><Data ss:Type="String">10.1.1.2'),
                    encoding='utf-8')
    with pytest.raises(ValueError, match='Row 5: formulas'):
        read_excel(path)


def test_old_xlsx_approved_file_still_reads(tmp_path):
    path = tmp_path / 'old.xlsx'
    _xlsx(path, ['Register', 'ApplicationName', 'RegistrationType', 'ParentApplication', 'IP', 'Port', '관측 Application'],
          [['Y', 'a1', 'SBA', 'TCP', '10.2.2.2', 443, 'HTTPS']], title='Registration')
    (group,) = read_excel(path)
    assert group['fields']['ServerPortRange'] == '443'


def test_not_a_spreadsheet(tmp_path):
    path = tmp_path / 'x.xml'
    path.write_text('<root/>', encoding='utf-8')
    with pytest.raises(ValueError, match='XML 스프레드시트 2003'):
        read_excel(path)
