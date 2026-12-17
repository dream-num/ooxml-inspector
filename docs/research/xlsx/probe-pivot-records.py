"""生成大缓存刷新输入，或独立核对 Excel 刷新后的记录。只使用 Python 标准库。"""

import argparse
from pathlib import Path
import re
import xml.etree.ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

FIXTURE = Path(__file__).resolve().parents[3] / "packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-records-inline.xlsx"
ROWS = 100_000


def values(i):
    return ("East", "West", "East", "North")[i % 4], ("Tea", "Coffee")[i % 2], i % 100 + 1


def source_row(row):
    region, product, amount = ("Region", "Product", "Amount") if row == 1 else values(row - 2)
    cells = []
    for column, value in zip("HIJ", (region, product, amount)):
        address = f"{column}{row}"
        if isinstance(value, str):
            cells.append(f'<c r="{address}" t="inlineStr"><is><t>{value}</t></is></c>')
        else:
            cells.append(f'<c r="{address}"><v>{value}</v></c>')
    return "".join(cells)


def generate(output):
    # 保留透视表和旧缓存，用合计与记录数确认 Excel 实际完成了刷新。
    with ZipFile(FIXTURE) as src, ZipFile(output, "x", ZIP_DEFLATED) as dest:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                xml = data.decode()
                old = {int(i): content for i, content in re.findall(r'<row r="(\d+)"[^>]*>(.*?)</row>', xml)}
                assert 13 in old and 'ref="A1:F13"' in xml
                rows = "".join(
                    f'<row r="{i}">{old.get(i, "")}{source_row(i)}</row>'
                    for i in range(1, ROWS + 2)
                )
                xml = xml.replace('ref="A1:F13"', f'ref="A1:J{ROWS + 1}"')
                data = re.sub(r"<sheetData>.*?</sheetData>", f"<sheetData>{rows}</sheetData>", xml).encode()
            if name == "xl/pivotCache/pivotCacheDefinition1.xml":
                assert b'refreshOnLoad="1"' in data and b'ref="A1:C5"' in data
                data = data.replace(b'ref="A1:C5"', f'ref="H1:J{ROWS + 1}"'.encode())
            dest.writestr(name, data)


def verify(path):
    with ZipFile(path) as book:
        definition = ET.fromstring(book.read("xl/pivotCache/pivotCacheDefinition1.xml"))
        assert int(definition.get("recordCount")) == ROWS
        field = definition.find("{*}cacheFields/{*}cacheField")
        regions = [item.get("v") for item in field.find("{*}sharedItems")]
        count = total = 0
        with book.open("xl/pivotCache/pivotCacheRecords1.xml") as stream:
            for _, row in ET.iterparse(stream):
                if row.tag.endswith("}r"):
                    assert [c.tag.split("}")[-1] for c in row] == ["x", "s", "n"]
                    key, product, amount = (c.get("v") for c in row)
                    assert (regions[int(key)], product, int(amount)) == values(count)
                    total += int(amount)
                    count += 1
                    row.clear()
                elif row.tag.endswith("}pivotCacheRecords"):
                    assert int(row.get("count")) == ROWS
        assert count == ROWS and total == 5_050_000
        print(f"{count} records, total {total}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("operation", choices=("generate", "verify"))
    parser.add_argument("path", type=Path)
    args = parser.parse_args()
    (generate if args.operation == "generate" else verify)(args.path)
