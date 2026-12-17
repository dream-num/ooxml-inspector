"""从混合图表样张生成分箱写法对照。只创建文件，不启动 Excel。"""

from pathlib import Path
from tempfile import mkdtemp
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[3]
SOURCE = ROOT / 'packages/xlsx/tests/fixtures/excel-native/drawing/chartex-mixed.xlsx'
CHART = 'xl/charts/chartEx1.xml'
ORIGINAL = b'<cx:binning intervalClosed="r" />'


def variants():
    yield 'left', '<cx:binning intervalClosed="l" />'
    yield 'bounds', '<cx:binning intervalClosed="r" underflow="3" overflow="30" />'
    for element in ('binCount', 'binSize'):
        for kind, child in (
            ('text', f'<cx:{element}>5</cx:{element}>'),
            ('attribute', f'<cx:{element} val="5"/>'),
        ):
            yield f'{element}-{kind}', f'<cx:binning intervalClosed="r">{child}</cx:binning>'


def main():
    folder = Path(mkdtemp(prefix='chartex-binning-'))
    with ZipFile(SOURCE) as book:
        parts = {key: book.read(key) for key in book.namelist()}
    for key, raw in parts.items():
        if key.endswith('.rels') and any(
            rel.get('TargetMode') == 'External' for rel in ET.fromstring(raw)
        ):
            raise ValueError('输入含外部关系')
    if parts[CHART].count(ORIGINAL) != 1:
        raise ValueError('未找到唯一的原生分箱声明')
    for name, replacement in variants():
        target = folder / f'{name}.xlsx'
        with ZipFile(target, 'x', ZIP_DEFLATED) as out:
            for key, raw in parts.items():
                if key == CHART:
                    raw = raw.replace(ORIGINAL, replacement.encode())
                    ET.fromstring(raw)
                out.writestr(key, raw)
        print(target)


if __name__ == '__main__':
    main()
