"""在 macOS Microsoft Excel 中通过最小合成双工作簿实测外部工作簿与工作表前缀结构化引用的 XML 写盘与直读行为。

仅依赖 Python 标准库与本机 Microsoft Excel（open + osascript）；所有临时工作簿创建于系统
临时目录，重存完成后以 saving no 关闭，不修改仓库文件。运行方式：

    python3 docs/research/xlsx/probe-external-structured-ref.py
"""

from __future__ import annotations

import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

SRC_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>"""

DST_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

SRC_WORKBOOK = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
    <sheet name="Sheet2" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"""

SRC_WORKBOOK_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>"""

DST_WORKBOOK = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""

DST_WORKBOOK_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""

SHEET1_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"""

TABLE1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:B3" totalsRowShown="0">
  <autoFilter ref="A1:B3"/>
  <tableColumns count="2">
    <tableColumn id="1" name="Amount"/>
    <tableColumn id="2" name="Unit Price"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"""

SRC_SHEET1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Amount</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Unit Price</t></is></c>
    </row>
    <row r="2">
      <c r="A2"><v>10</v></c>
      <c r="B2"><v>25</v></c>
    </row>
    <row r="3">
      <c r="A3"><v>5</v></c>
      <c r="B3"><v>15</v></c>
    </row>
  </sheetData>
  <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
</worksheet>"""

EMPTY_SHEET = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>0</v></c></row></sheetData>
</worksheet>"""


def make_zip(path: Path, files: dict[str, str]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in files.items():
            zf.writestr(name, content)


def replace_sheet1_formula(base_xlsx: Path, out_xlsx: Path, formula: str) -> None:
    sheet_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="2"><c r="B2"><f>{formula}</f></c></row>
  </sheetData>
</worksheet>"""
    with zipfile.ZipFile(base_xlsx, "r") as zin, zipfile.ZipFile(out_xlsx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == "xl/worksheets/sheet1.xml":
                zout.writestr(item.filename, sheet_xml)
            elif item.filename == "xl/calcChain.xml":
                continue
            else:
                zout.writestr(item, zin.read(item.filename))


def read_cell_xml(xlsx_path: Path, cell_ref: str) -> tuple[str | None, str | None]:
    with zipfile.ZipFile(xlsx_path) as zf:
        root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        for cell in root.iter():
            if cell.tag.endswith("}c") and cell.attrib.get("r") == cell_ref:
                formula = next((x.text for x in cell if x.tag.endswith("}f")), None)
                val = next((x.text for x in cell if x.tag.endswith("}v")), None)
                return formula, val
    return None, None


def roundtrip_single(xlsx_path: Path) -> int:
    subprocess.run(["open", "-g", "-a", "Microsoft Excel", str(xlsx_path)], check=True)
    script = f'''
with timeout of 25 seconds
    tell application "Microsoft Excel"
        repeat 80 times
            if exists workbook "{xlsx_path.name}" then exit repeat
            delay 0.2
        end repeat
        if not (exists workbook "{xlsx_path.name}") then error "Workbook did not open within 16s"
        set wb to workbook "{xlsx_path.name}"
        save wb
        close wb saving no
    end tell
end timeout
'''
    proc = subprocess.run(["osascript", "-"], input=script, text=True, check=False)
    return proc.returncode


def main() -> int:
    with tempfile.TemporaryDirectory(prefix="ooxml-probe-ext-sref-") as tmp:
        tmp_dir = Path(tmp)
        src = tmp_dir / "extsrc.xlsx"
        dst = tmp_dir / "extdst.xlsx"
        make_zip(
            src,
            {
                "[Content_Types].xml": SRC_CONTENT_TYPES,
                "_rels/.rels": RELS,
                "xl/workbook.xml": SRC_WORKBOOK,
                "xl/_rels/workbook.xml.rels": SRC_WORKBOOK_RELS,
                "xl/worksheets/sheet1.xml": SRC_SHEET1,
                "xl/worksheets/sheet2.xml": EMPTY_SHEET,
                "xl/worksheets/_rels/sheet1.xml.rels": SHEET1_RELS,
                "xl/tables/table1.xml": TABLE1,
            },
        )
        make_zip(
            dst,
            {
                "[Content_Types].xml": DST_CONTENT_TYPES,
                "_rels/.rels": RELS,
                "xl/workbook.xml": DST_WORKBOOK,
                "xl/_rels/workbook.xml.rels": DST_WORKBOOK_RELS,
                "xl/worksheets/sheet1.xml": EMPTY_SHEET,
            },
        )

        # 1. 对象模型原生写入外部结构化引用并保存（保持 extsrc.xlsx 打开以建立有效 externalLink1）
        subprocess.run(["open", "-g", "-a", "Microsoft Excel", str(src)], check=True)
        subprocess.run(["open", "-g", "-a", "Microsoft Excel", str(dst)], check=True)
        write_script = f'''
with timeout of 25 seconds
    tell application "Microsoft Excel"
        repeat 80 times
            if (exists workbook "{src.name}") and (exists workbook "{dst.name}") then exit repeat
            delay 0.2
        end repeat
        if not (exists workbook "{src.name}") or not (exists workbook "{dst.name}") then error "Workbooks did not open"
        set wbDst to workbook "{dst.name}"
        set wsDst to worksheet 1 of wbDst
        set formula of range "B2" of wsDst to "=SUM(extsrc.xlsx!Table1[Amount])"
        set formula of range "B3" of wsDst to "=SUM(extsrc.xlsx!Table1[[#Data],[Amount]])"
        set formula of range "B4" of wsDst to "=SUM(extsrc.xlsx!Table1[[#Headers],[#Data],[Amount]:[Unit Price]])"
        save wbDst
        close wbDst saving no
    end tell
end timeout
'''
        proc = subprocess.run(["osascript", "-"], input=write_script, text=True, check=False)
        if proc.returncode != 0:
            return proc.returncode

        for ref in ("B2", "B3", "B4"):
            f, v = read_cell_xml(dst, ref)
            print(f"native {ref:4s} | xml_f={f!r} | v={v!r}")

        # 2. 在 extsrc.xlsx 保持打开状态下直读各类外部工作簿前缀 XML 形态
        ext_cases = [
            ("bang-table", "SUM([1]!Table1[Amount])"),
            ("no-bang-table", "SUM([1]Table1[Amount])"),
            ("quoted-bang-table", "SUM('[1]'!Table1[Amount])"),
            ("book-sheet-bang-table", "SUM([1]Sheet1!Table1[Amount])"),
            ("bang-table-range", "SUM([1]!Table1[Amount]:[1]!Table1[Unit Price])"),
        ]
        for label, formula in ext_cases:
            case_file = tmp_dir / f"case-{label}.xlsx"
            replace_sheet1_formula(dst, case_file, formula)
            rc = roundtrip_single(case_file)
            if rc != 0:
                return rc
            f, v = read_cell_xml(case_file, "B2")
            print(f"ext    {label:22s} | xml_f={f!r} | v={v!r}")

        subprocess.run(
            ["osascript", "-e", f'tell application "Microsoft Excel" to close workbook "{src.name}" saving no'],
            check=False,
        )

        # 3. 本地工作表/3D/省略表名前缀直读测试
        local_cases = [
            ("local-sheet-table", "SUM(Sheet1!Table1[Amount])"),
            ("local-sheet2-table", "SUM(Sheet2!Table1[Amount])"),
            ("local-3d-table", "SUM(Sheet1:Sheet2!Table1[Amount])"),
            ("local-sheet-omitted", "SUM(Sheet1![#Data])"),
        ]
        for label, formula in local_cases:
            local_file = tmp_dir / f"case-{label}.xlsx"
            local_sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Amount</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Unit Price</t></is></c>
    </row>
    <row r="2">
      <c r="A2"><v>10</v></c>
      <c r="B2"><v>25</v></c>
      <c r="D2"><f>{formula}</f></c>
    </row>
    <row r="3">
      <c r="A3"><v>5</v></c>
      <c r="B3"><v>15</v></c>
    </row>
  </sheetData>
  <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
</worksheet>"""
            make_zip(
                local_file,
                {
                    "[Content_Types].xml": SRC_CONTENT_TYPES,
                    "_rels/.rels": RELS,
                    "xl/workbook.xml": SRC_WORKBOOK,
                    "xl/_rels/workbook.xml.rels": SRC_WORKBOOK_RELS,
                    "xl/worksheets/sheet1.xml": local_sheet,
                    "xl/worksheets/sheet2.xml": EMPTY_SHEET,
                    "xl/worksheets/_rels/sheet1.xml.rels": SHEET1_RELS,
                    "xl/tables/table1.xml": TABLE1,
                },
            )
            rc = roundtrip_single(local_file)
            if rc != 0:
                return rc
            f, v = read_cell_xml(local_file, "D2")
            print(f"local  {label:22s} | xml_f={f!r} | v={v!r}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
