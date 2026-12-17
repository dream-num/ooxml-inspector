"""核对 Sales 样张的透视表与工作簿是否指向同一个缓存定义，详见 pivot-caches.md。"""

import posixpath
from pathlib import Path
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile


SHEET = 'xl/worksheets/sheet1.xml'
BOOK = 'xl/workbook.xml'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
MAIN = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def targets(archive, part, kind):
    directory, filename = posixpath.split(part)
    rels = posixpath.join(directory, '_rels', filename + '.rels')
    return {
        node.attrib['Id']: posixpath.normpath(posixpath.join(directory, node.attrib['Target']))
        for node in ET.fromstring(archive.read(rels))
        if node.attrib['Type'] == f'{REL}/{kind}'
    }


def inspect(path):
    with ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read(BOOK))
        definitions = targets(archive, BOOK, 'pivotCacheDefinition')
        caches = {}
        for ref in workbook.findall(f'{MAIN}pivotCaches/{MAIN}pivotCache'):
            key = int(ref.attrib['cacheId'])
            rid = ref.attrib[f'{{{REL}}}id']
            if key in caches:
                raise ValueError(f'Duplicate cacheId {key}')
            caches[key] = definitions[rid]
            print(path.name, key, rid, caches[key])

        groups = {}
        for part in targets(archive, SHEET, 'pivotTable').values():
            table = ET.fromstring(archive.read(part))
            cache = caches[int(table.attrib['cacheId'])]
            if list(targets(archive, part, 'pivotCacheDefinition').values()) != [cache]:
                raise ValueError(f'Cache mismatch for {part}')
            groups.setdefault(cache, []).append(table.attrib['name'])

        # 本组样张中每个定义都有透视表使用，且数据均来自工作表。
        if not groups or set(groups) != set(caches.values()):
            raise ValueError('Unexpected cache usage')
        result = {}
        for part, names in groups.items():
            cache = ET.fromstring(archive.read(part))
            source = cache.find(f'{MAIN}cacheSource/{MAIN}worksheetSource')
            if source is None:
                raise ValueError(f'No worksheet source for {part}')
            result[tuple(sorted(names))] = (
                source.attrib['sheet'], source.attrib['ref'], int(cache.attrib['recordCount']),
            )
        return result


if __name__ == '__main__':
    if len(sys.argv) != 2:
        sys.exit('usage: python3 probe-pivot-caches.py <roundtrip-directory>')
    folder = Path(sys.argv[1])
    before = inspect(folder / 'before.xlsx')
    after = inspect(folder / 'after.xlsx')
    print(before, '->', after)
    if before != after:
        sys.exit('Pivot table grouping, sources or counts changed')
