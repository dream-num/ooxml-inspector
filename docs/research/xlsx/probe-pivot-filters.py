"""从两份已脱敏的透视表样张构造高级筛选输入。默认仅写入新目录。"""

import argparse
import hashlib
from pathlib import Path
import subprocess
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[3]
FIXTURES = ROOT / "packages/xlsx/tests/fixtures"
TABLE = "xl/pivotTables/pivotTable1.xml"
ROUNDTRIP = ROOT / ".agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh"
SOURCES = {
    "excel-native/worksheet/pivot-table-column": "89e7cc3b3fcda33864009a3335c7582eb8bdf54f629c5757a29b03645e78ae56",
    "excel-resaved/workbook/pivot-cache-dates": "449dd10c853308eee5bcd1a2b17e9ac476f6fb4821656c3c394e9b23775b88e4",
}


def rule(kind, condition, attrs="", field=0, index=1):
    return (
        f'<filter fld="{field}" type="{kind}" id="{index}"{attrs}>'
        '<autoFilter ref="A1"><filterColumn colId="0">'
        f'{condition}</filterColumn></autoFilter></filter>'
    )


def custom(value, op="equal"):
    return f'<customFilters><customFilter operator="{op}" val="{value}"/></customFilters>'


def between(low, high):
    return (
        '<customFilters and="1">'
        f'<customFilter operator="greaterThanOrEqual" val="{low}"/>'
        f'<customFilter operator="lessThanOrEqual" val="{high}"/></customFilters>'
    )


def whole_day(rule_xml, value):
    ext = (
        '<extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}">'
        '<x15:pivotFilter xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" '
        f'useWholeDay="{value}"/></ext></extLst>'
    )
    return rule_xml.replace("</filter>", ext + "</filter>")


def inputs():
    value = rule("valueGreaterThan", custom("5", "greaterThan"), ' iMeasureFld="0"')
    yield "caption", rule("captionBeginsWith", custom("E*"), ' stringValue1="E"')
    yield "value", value
    yield "rank", rule("count", '<top10 val="2"/>', ' iMeasureFld="0"')
    yield "bottom", rule("count", '<top10 top="0" val="1"/>', ' iMeasureFld="0"')
    yield "pair", value + rule("captionEqual", custom("Coffee"), ' stringValue1="Coffee"', 1, 2)
    yield "between", rule("captionBetween", between("E", "P"), ' stringValue1="E" stringValue2="P"')
    yield "no-field", value.replace(' iMeasureFld="0"', "")
    yield "order", value.replace(' id="1"', ' id="12" evalOrder="-1" name="Large" description="Above five"')
    date = rule("dateBetween", between(45003, 45004))
    yield "date", date
    yield "date-whole", whole_day(date, 1)
    yield "date-off", whole_day(date, 0)
    yield "date-time", date
    yield "date-time-whole", whole_day(date, 1)
    yield "date-month", rule("M3", '<dynamicFilter type="M3"/>')


def write(dest, rules):
    fixture = "excel-resaved/workbook/pivot-cache-dates" if dest.stem.startswith("date") else "excel-native/worksheet/pivot-table-column"
    source = FIXTURES / f"{fixture}.xlsx"
    if hashlib.sha256(source.read_bytes()).hexdigest() != SOURCES[fixture]:
        raise ValueError(f"原样张已变化，请核对工作簿和试验条件 {source.name}")
    count = rules.count("<filter ")
    filters = f'<filters count="{count}">{rules}</filters>'
    with ZipFile(source) as original, ZipFile(dest, "x", ZIP_DEFLATED) as out:
        for name in original.namelist():
            content = original.read(name)
            if dest.stem.startswith("date-time") and name == "xl/worksheets/sheet1.xml":
                cell = b'<c r="A4" s="3"><v>45004</v></c>'
                if content.count(cell) != 1:
                    raise ValueError("无法定位结束日的 A4")
                content = content.replace(cell, cell.replace(b"45004", b"45004.5"))
            if name == TABLE:
                xml = content.decode()
                start = xml.index("<extLst>", xml.index("<pivotTableStyleInfo"))
                content = (xml[:start] + filters + xml[start:]).encode()
            out.writestr(name, content)


def refresh(path):
    # 只在内存中的脚本副本增加透视表读数，沿用原有的路径与只读检查。
    template = ROUNDTRIP.read_text()
    hook = "if not noSave then save targetBook"
    if template.count(hook) != 1:
        raise ValueError("请核对 Excel 重存脚本中的保存位置")
    probe = '''set sh to worksheet "Sales" of targetBook
            set pt to pivot table 1 of sh
            log (get value of range "A9:D14" of sh)
            if not (refresh table pt) then error "PivotTable refresh failed"
            log (get value of range "A9:D14" of sh)
            save targetBook'''
    result = subprocess.run(
        ["bash", "-c", template.replace(hook, probe), "roundtrip", str(path)],
        stdout=subprocess.PIPE, text=True,
        env={**__import__("os").environ, "OFFICE_DIALOG_LIB": str(ROUNDTRIP.with_name("_office-dialog-lib.sh"))},
    )
    print(result.stdout, end="")
    result.check_returncode()
    folder = Path(next(line[8:] for line in result.stdout.splitlines() if line.startswith("scratch=")))
    for stage in ("before", "after"):
        with ZipFile(folder / f"{stage}.xlsx") as archive:
            node = ElementTree.fromstring(archive.read(TABLE)).find("{*}filters")
            print(stage, ElementTree.tostring(node, encoding="unicode") if node is not None else "无筛选")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--excel", action="store_true", help="用 Mac Excel 串行刷新并重存测试副本")
    parser.add_argument("--case", choices=dict(inputs()), help="只运行一项")
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=False)
    for name, rules in inputs():
        if args.case and args.case != name:
            continue
        dest = args.output / f"{name}.xlsx"
        write(dest, rules)
        print(dest, flush=True)
        if args.excel:
            refresh(dest)
