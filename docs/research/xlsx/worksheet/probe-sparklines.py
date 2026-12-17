"""在 Mac Excel 中重存迷你图对照样张。运行方式见 x14-sparklines.md。"""

from pathlib import Path
from subprocess import PIPE, run
from tempfile import mkdtemp
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import xlsxwriter


ROOT = Path(__file__).resolve().parents[4]
FIXTURES = ROOT / 'packages/xlsx/tests/fixtures'
ROUNDTRIP = ROOT / '.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh'
SHEET = 'xl/worksheets/sheet1.xml'
NS = {
    's': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'x': 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
    'm': 'http://schemas.microsoft.com/office/excel/2006/main',
    'r': 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
}


def generate_groups(path):
    with xlsxwriter.Workbook(path) as book:
        sheet = book.add_worksheet('Report')
        data = book.add_worksheet('Source Data')
        data.write_row('A1', [45000, 45002, 45004, 45007])
        data.write_row('A2', [-2, 3, None, 7])
        data.write_row('A3', [1, 2, -3, 4])
        sheet.write_row('A1', [3, -1, None, 6])
        sheet.write_row('A2', [4, 0, -1, 5])
        sheet.write_row('A3', [1, 3, 4, 5])
        sheet.write_row('A4', [1, 2, 3, 8])
        sheet.add_sparkline('E1', {
            'location': ['E1', 'E2'], 'range': ["'Source Data'!A2:D2", "'Source Data'!A3:D3"],
            'date_axis': "'Source Data'!A1:D1", 'empty_cells': 'connect', 'markers': True,
            'series_color': '#224466', 'weight': 1.5, 'show_hidden': True,
        })
        sheet.add_sparkline('F1', {
            'range': 'A1:D1', 'type': 'column', 'min': -5, 'max': 10, 'negative_points': True,
            'axis': True, 'reverse': True, 'empty_cells': 'zero',
        })
        sheet.add_sparkline('G1', {
            'range': 'A2:D2', 'type': 'win_loss', 'high_point': True, 'low_point': True,
            'first_point': True, 'last_point': True, 'min': 'group', 'max': 'group',
        })


DEFAULTS = {
    'type': 'line', 'displayEmptyCellsAs': 'zero', 'lineWeight': '0.75',
    'markers': '0', 'displayHidden': '0',
}


def generate_edge(source, path, field):
    if field == 'target-flags':
        old = b'<xm:sqref>E1</xm:sqref>'
        new = b'<xm:sqref edited="1" split="0" adjusted="1" adjust="1">E1</xm:sqref>'
    elif field == 'missing-source':
        old, new = b'<xm:f>Trend!A2:D2</xm:f>', b''
    else:
        old = b'displayEmptyCellsAs="gap"'
        new = f'{field}="{DEFAULTS[field]}"'.encode()
        if field != 'displayEmptyCellsAs':
            new += b' ' + old
    with ZipFile(source) as original, ZipFile(path, 'w', ZIP_DEFLATED) as copy:
        for name in original.namelist():
            content = original.read(name)
            if name == SHEET:
                if content.count(old) != 1:
                    raise ValueError(f'Expected exactly one {old!r}')
                content = content.replace(old, new)
            copy.writestr(name, content)


def groups(path):
    with ZipFile(path) as archive:
        sheet = ET.fromstring(archive.read(SHEET))
    result = {}
    for group in sheet.findall('s:extLst/s:ext/x:sparklineGroups/x:sparklineGroup', NS):
        targets = tuple(node.text for node in group.findall('x:sparklines/x:sparkline/m:sqref', NS))
        if not targets or targets in result:
            raise ValueError(f'Unexpected targets: {targets}')
        # 节点的命名空间、顺序、文本和属性均参与比较，属性顺序除外。
        result[targets] = [(e.tag, dict(e.attrib), e.text) for e in group.iter()]
    return result


def verify(path, mode):
    result = run(['bash', ROUNDTRIP, path], stdout=PIPE, text=True)
    if result.returncode:
        print(result.stdout)
        result.check_returncode()
    folder = Path(result.stdout.splitlines()[0].removeprefix('scratch='))
    before, after = groups(folder / 'before.xlsx'), groups(folder / 'after.xlsx')
    print(mode, folder, list(before), '->', list(after))
    if mode == 'groups':
        if set(before) != {('E1', 'E2'), ('F1',), ('G1',)}:
            raise ValueError('Unexpected sparkline groups')
        uids = {nodes[0][1].pop('{' + NS['r'] + '}uid') for nodes in after.values()}
        if len(uids) != 3:
            raise ValueError('Expected three distinct group IDs')
    elif mode == 'target-flags':
        nodes = before[('E1', 'E2')]
        attrs, = [attrs for tag, attrs, text in nodes
                  if tag == '{' + NS['m'] + '}sqref' and text == 'E1']
        if attrs != {'edited': '1', 'split': '0', 'adjusted': '1', 'adjust': '1'}:
            raise ValueError('Unexpected E1 target attributes')
        attrs.clear()  # Excel 重存后省略这四个属性，目标文本仍参与下方比较。
    elif mode in DEFAULTS:
        attrs = before[('E1', 'E2')][0][1]
        if attrs.pop(mode) != DEFAULTS[mode]:
            raise ValueError(f'Unexpected input for {mode}')
    if not before or before != after:
        raise ValueError(f'Inspect remaining XML differences in {folder}')


if __name__ == '__main__':
    scratch = Path(mkdtemp(prefix='sparkline-probes-'))
    print('XlsxWriter', xlsxwriter.__version__, scratch)
    native = FIXTURES / 'excel-native/worksheet/sparkline-lines.xlsx'
    generate_groups(scratch / 'groups.xlsx')
    verify(native, 'native')
    for field in [*DEFAULTS, 'missing-source', 'target-flags']:
        path = scratch / f'{field}.xlsx'
        generate_edge(native, path, field)
        verify(path, field)
    verify(scratch / 'groups.xlsx', 'groups')
    verify(FIXTURES / 'excel-resaved/worksheet/sparkline-groups.xlsx', 'saved')
