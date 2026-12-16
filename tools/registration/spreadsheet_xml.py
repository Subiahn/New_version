"""XML 스프레드시트 2003(SpreadsheetML) 쓰기·읽기.

사내 DRM이 .xlsx를 저장할 때 암호화하므로, 등록 검토 Excel은 Excel이 그대로 열고 저장할 수 있는
"XML 스프레드시트 2003"(.xml) 형식으로 만든다. Excel에서 열어 고친 뒤 [저장]하면 같은 형식으로 저장된다.

- 쓰기: 셀 서식(채우기·굵게·줄바꿈), 열 너비·숨김, 틀 고정, 자동 필터, 메모, 셀 병합,
  목록 드롭다운(데이터 유효성 검사), 조건부 서식, 이름 정의, 인쇄(가로·폭 1페이지).
  열 그룹(+ 접기)은 이 형식이 저장하지 못하므로 숨김 열로 대신한다.
- 읽기: .xml(SpreadsheetML)과 .xlsx를 같은 모양으로 읽는다 (파일 내용으로 형식을 판단).
"""
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from xml.sax.saxutils import escape

SS = 'urn:schemas-microsoft-com:office:spreadsheet'
X = 'urn:schemas-microsoft-com:office:excel'
HTML = 'http://www.w3.org/TR/REC-html40'
_BAD_CHARS = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f]')


def _text(value):
    """XML에 넣을 수 없는 제어 문자를 빼고 이스케이프한다. 줄바꿈은 Excel 방식(&#10;)으로."""
    value = _BAD_CHARS.sub('', str(value))
    return escape(value, {'"': '&quot;'}).replace('\r\n', '\n').replace('\n', '&#10;')


def quote_sheet(name):
    return "'" + name.replace("'", "''") + "'"


def r1c1(row1, col1, row2=None, col2=None):
    ref = f'R{row1}C{col1}'
    if row2 is not None:
        ref += f':R{row2}C{col2}'
    return ref


class Style:
    def __init__(self, bold=False, color=None, fill=None, wrap=False, valign=None):
        self.bold, self.color, self.fill, self.wrap, self.valign = bold, color, fill, wrap, valign

    def key(self):
        return (self.bold, self.color, self.fill, self.wrap, self.valign)


class Sheet:
    """한 시트. 행·열 번호는 1부터 (Excel과 같음)."""

    def __init__(self, name):
        self.name = name
        self.rows = []            # 행마다 [value, ...]
        self.styles = {}          # (row, col) -> Style
        self.comments = {}        # (row, col) -> text
        self.merges = {}          # (row, col) -> 오른쪽으로 합칠 칸 수
        self.row_heights = {}     # row -> points
        self.widths = {}          # col -> 글자 수 기준 너비
        self.hidden_cols = set()
        self.validations = []     # dict(range, type, value, strict)
        self.conditions = []      # dict(range, formula, fill)
        self.freeze = None        # (rows, cols)
        self.autofilter = None    # (row1, col1, row2, col2)
        self.landscape_fit_width = False
        self.text_cols = set()    # 항상 문자열로 쓸 열 (외부 값이 숫자·수식으로 바뀌지 않게)

    def append(self, values):
        self.rows.append(list(values))
        return len(self.rows)

    def style_range(self, row1, col1, row2, col2, style):
        for r in range(row1, row2 + 1):
            for c in range(col1, col2 + 1):
                self.styles[(r, c)] = style


def _style_xml(style_id, style):
    parts = [f'<Style ss:ID="{style_id}">']
    align = []
    if style.valign:
        align.append(f'ss:Vertical="{style.valign}"')
    if style.wrap:
        align.append('ss:WrapText="1"')
    if align:
        parts.append('<Alignment ' + ' '.join(align) + '/>')
    font = ['ss:FontName="맑은 고딕"', 'x:CharSet="129"', 'ss:Size="10"']
    if style.bold:
        font.append('ss:Bold="1"')
    if style.color:
        font.append(f'ss:Color="#{style.color}"')
    parts.append('<Font ' + ' '.join(font) + '/>')
    if style.fill:
        parts.append(f'<Interior ss:Color="#{style.fill}" ss:Pattern="Solid"/>')
    parts.append('</Style>')
    return ''.join(parts)


def _cell_xml(value, style_id, index, merge, comment, force_text):
    attrs = []
    if index:
        attrs.append(f'ss:Index="{index}"')
    if style_id:
        attrs.append(f'ss:StyleID="{style_id}"')
    if merge:
        attrs.append(f'ss:MergeAcross="{merge}"')
    inner = ''
    if value not in (None, ''):
        if isinstance(value, bool) or not isinstance(value, (int, float)) or force_text:
            inner = f'<Data ss:Type="String">{_text(value)}</Data>'
        else:
            inner = f'<Data ss:Type="Number">{value}</Data>'
    if comment:
        inner += (f'<Comment ss:Author="make_registration"><ss:Data xmlns="{HTML}">'
                  f'{_text(comment)}</ss:Data></Comment>')
    return f'<Cell {" ".join(attrs)}>{inner}</Cell>' if attrs or inner else '<Cell/>'


def _worksheet_xml(sheet, style_ids, selected):
    out = [f'<Worksheet ss:Name="{_text(sheet.name)}">']
    max_col = max([len(r) for r in sheet.rows] + [max(sheet.widths, default=0)] + [1])
    if sheet.autofilter:
        out.append(f'<Names><NamedRange ss:Name="_FilterDatabase" ss:RefersTo="={_text(quote_sheet(sheet.name))}!'
                   f'{r1c1(*sheet.autofilter)}" ss:Hidden="1"/></Names>')
    out.append(f'<Table ss:ExpandedColumnCount="{max_col}" ss:ExpandedRowCount="{max(1, len(sheet.rows))}" '
               'x:FullColumns="1" x:FullRows="1" ss:DefaultRowHeight="16.5">')
    for col in range(1, max_col + 1):
        attrs = [f'ss:Index="{col}"', f'ss:Width="{round(sheet.widths.get(col, 12) * 6.5, 2)}"']
        if col in sheet.hidden_cols:
            attrs.append('ss:Hidden="1"')
        out.append('<Column ' + ' '.join(attrs) + ' ss:AutoFitWidth="0"/>')
    for r, values in enumerate(sheet.rows, 1):
        height = sheet.row_heights.get(r)
        out.append(f'<Row ss:AutoFitHeight="0" ss:Height="{height}">' if height else '<Row>')
        expected, skip_until = 1, 0
        for c, value in enumerate(values, 1):
            if c <= skip_until:
                continue
            style = sheet.styles.get((r, c))
            comment = sheet.comments.get((r, c))
            merge = sheet.merges.get((r, c), 0)
            if value in (None, '') and not style and not comment and not merge:
                continue
            out.append(_cell_xml(value, style_ids.get(style.key()) if style else None,
                                 c if c != expected else None, merge, comment, c in sheet.text_cols))
            expected = c + merge + 1
            skip_until = c + merge
        # 값이 없는 칸에도 서식(예: 입력 칸 노란색)이 있으면 쓴다
        for c in sorted(k[1] for k in sheet.styles if k[0] == r and k[1] > len(values)):
            out.append(_cell_xml('', style_ids[sheet.styles[(r, c)].key()], c if c != expected else None, 0, None, False))
            expected = c + 1
        out.append('</Row>')
    out.append('</Table>')

    out.append(f'<WorksheetOptions xmlns="{X}">')
    if sheet.landscape_fit_width:
        out.append('<PageSetup><Layout x:Orientation="Landscape"/></PageSetup><FitToPage/>'
                   '<Print><FitHeight>0</FitHeight><ValidPrinterInfo/><PaperSizeIndex>9</PaperSizeIndex></Print>')
    if selected:
        out.append('<Selected/>')
    if sheet.freeze:
        rows, cols = sheet.freeze
        out.append('<FreezePanes/><FrozenNoSplit/>')
        if rows:
            out.append(f'<SplitHorizontal>{rows}</SplitHorizontal><TopRowBottomPane>{rows}</TopRowBottomPane>')
        if cols:
            out.append(f'<SplitVertical>{cols}</SplitVertical><LeftColumnRightPane>{cols}</LeftColumnRightPane>')
        out.append(f'<ActivePane>{0 if rows and cols else 2 if rows else 1}</ActivePane>')
    out.append('</WorksheetOptions>')
    if sheet.autofilter:
        out.append(f'<AutoFilter x:Range="{r1c1(*sheet.autofilter)}" xmlns="{X}"></AutoFilter>')
    for v in sheet.validations:
        out.append(f'<DataValidation xmlns="{X}"><Range>{v["range"]}</Range><Type>List</Type>'
                   f'<Value>{_text(v["value"])}</Value>')
        if v.get('strict'):
            out.append('<ErrorTitle>허용값 확인</ErrorTitle><ErrorMessage>목록에서 값을 선택하세요.</ErrorMessage>')
        else:
            out.append('<ErrorHide/>')  # 목록에 없는 값도 직접 입력 가능
        out.append('</DataValidation>')
    for cond in sheet.conditions:
        out.append(f'<ConditionalFormatting xmlns="{X}"><Range>{cond["range"]}</Range><Condition>'
                   f'<Value1>{_text(cond["formula"])}</Value1>'
                   f"<Format Style='background:#{cond['fill']}'/></Condition></ConditionalFormatting>")
    out.append('</Worksheet>')
    return ''.join(out)


def write_workbook(path, sheets, names=None):
    """시트 목록을 XML 스프레드시트 2003 파일로 저장한다. names: {이름: '=\'시트\'!R2C1:R9C1'}"""
    style_ids = {}
    style_defs = ['<Style ss:ID="Default" ss:Name="Normal"><Alignment ss:Vertical="Center"/>'
                  '<Font ss:FontName="맑은 고딕" x:CharSet="129" ss:Size="10"/></Style>']
    for sheet in sheets:
        for style in sheet.styles.values():
            if style.key() not in style_ids:
                style_ids[style.key()] = f's{len(style_ids) + 1}'
                style_defs.append(_style_xml(style_ids[style.key()], style))
    out = ['<?xml version="1.0" encoding="UTF-8"?>\n<?mso-application progid="Excel.Sheet"?>\n',
           f'<Workbook xmlns="{SS}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="{X}" '
           f'xmlns:ss="{SS}" xmlns:html="{HTML}">',
           f'<ExcelWorkbook xmlns="{X}"><ProtectStructure>False</ProtectStructure>'
           '<ProtectWindows>False</ProtectWindows></ExcelWorkbook>',
           '<Styles>' + ''.join(style_defs) + '</Styles>']
    if names:
        out.append('<Names>' + ''.join(f'<NamedRange ss:Name="{_text(n)}" ss:RefersTo="{_text(ref)}"/>'
                                       for n, ref in names.items()) + '</Names>')
    for i, sheet in enumerate(sheets):
        out.append(_worksheet_xml(sheet, style_ids, i == 0))
    out.append('</Workbook>\n')
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(''.join(out), encoding='utf-8')
    return path


# ---------------------------------------------------------------- 읽기

def is_xlsx(path):
    with open(path, 'rb') as f:
        return f.read(4) == b'PK\x03\x04'


def _number_text(raw):
    raw = (raw or '').strip()
    try:
        number = float(raw)
    except ValueError:
        return raw
    return str(int(number)) if number.is_integer() else raw


def _read_xml(path):
    """SpreadsheetML → {시트 이름: [(행 번호, [값...], 수식 있음)]}. 값은 문자열."""
    try:
        root = ET.parse(path).getroot()
    except ET.ParseError as exc:
        raise ValueError(f'Not an Excel XML spreadsheet ({exc}). Save it in Excel as "XML 스프레드시트 2003 (*.xml)"') from None
    ns = {'ss': SS}
    if root.tag != f'{{{SS}}}Workbook':
        raise ValueError('Not an Excel XML spreadsheet (root is not Workbook). '
                         'Save it in Excel as "XML 스프레드시트 2003 (*.xml)"')
    tables = {}
    for ws in root.findall('ss:Worksheet', ns):
        name = ws.get(f'{{{SS}}}Name', '')
        rows = []
        table = ws.find('ss:Table', ns)
        row_number = 0
        for row in (table.findall('ss:Row', ns) if table is not None else []):
            index = row.get(f'{{{SS}}}Index')
            row_number = int(index) if index else row_number + 1
            values, formula, col = [], False, 0
            for cell in row.findall('ss:Cell', ns):
                cindex = cell.get(f'{{{SS}}}Index')
                col = int(cindex) if cindex else col + 1
                if cell.get(f'{{{SS}}}Formula'):
                    formula = True
                data = cell.find('ss:Data', ns)  # 바로 아래 Data만 (메모 안의 Data는 값이 아님)
                value = ''
                if data is not None:
                    value = ''.join(data.itertext())
                    if data.get(f'{{{SS}}}Type') == 'Number':
                        value = _number_text(value)
                while len(values) < col - 1:
                    values.append('')
                values.append(value.strip())
                col += int(cell.get(f'{{{SS}}}MergeAcross') or 0)
            rows.append((row_number, values, formula))
        tables[name] = rows
    return tables


def _cell_text(value):
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _read_xlsx(path):
    import warnings
    from openpyxl import load_workbook
    with warnings.catch_warnings():
        # Excel이 저장하면서 바꾼 드롭다운(다른 시트 목록) 형식 경고는 내용과 무관하므로 숨긴다.
        warnings.filterwarnings('ignore', message='Data Validation extension is not supported')
        wb = load_workbook(path, read_only=True, data_only=False)
    try:
        tables = {}
        for ws in wb.worksheets:
            rows = []
            for number, cells in enumerate(ws.iter_rows(), 1):
                rows.append((number, [_cell_text(c.value) for c in cells], any(c.data_type == 'f' for c in cells)))
            tables[ws.title] = rows
        return tables
    finally:
        wb.close()


def read_tables(path):
    """.xml(XML 스프레드시트 2003) 또는 .xlsx를 읽는다. 반환: {시트: [(행 번호, [값], 수식 있음)]} (시트 순서 유지)."""
    return _read_xlsx(path) if is_xlsx(path) else _read_xml(path)
