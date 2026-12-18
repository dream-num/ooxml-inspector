"""在 macOS Microsoft Excel 中通过最小合成双工作簿与单工作簿实测外部工作簿与工作表前缀结构化引用的 XML 写盘与直读行为。

仅依赖 Python 标准库与本机 Microsoft Excel（open + osascript）；所有临时工作簿创建于系统
临时目录并使用单次运行唯一文件名，操作前通过 full name 核验目标路径归属本次临时目录，
结束后以 saving no 关闭，不修改仓库或用户已有工作簿。运行方式：

    python3 docs/research/xlsx/probe-external-structured-ref.py
"""

from __future__ import annotations

import secrets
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

TABLE1_2COL = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:B3" totalsRowShown="0">
  <autoFilter ref="A1:B3"/>
  <tableColumns count="2">
    <tableColumn id="1" name="Amount"/>
    <tableColumn id="2" name="Unit Price"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"""

TABLE1_3COL = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:C3" totalsRowShown="0">
  <autoFilter ref="A1:C3"/>
  <tableColumns count="3">
    <tableColumn id="1" name="Amount"/>
    <tableColumn id="2" name="Unit Price"/>
    <tableColumn id="3" name="Calc"/>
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

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def make_zip(path: Path, files: dict[str, str]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in files.items():
            zf.writestr(name, content)


def strip_calc_chain_from_content_types(raw: bytes) -> bytes:
    ET.register_namespace("", CT_NS)
    root = ET.fromstring(raw)
    for child in list(root):
        if child.tag == f"{{{CT_NS}}}Override" and child.attrib.get("PartName") == "/xl/calcChain.xml":
            root.remove(child)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def strip_calc_chain_from_rels(raw: bytes) -> bytes:
    ET.register_namespace("", REL_NS)
    root = ET.fromstring(raw)
    for child in list(root):
        if child.tag == f"{{{REL_NS}}}Relationship" and child.attrib.get("Target") == "calcChain.xml":
            root.remove(child)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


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
            elif item.filename == "[Content_Types].xml":
                zout.writestr(item.filename, strip_calc_chain_from_content_types(zin.read(item.filename)))
            elif item.filename == "xl/_rels/workbook.xml.rels":
                zout.writestr(item.filename, strip_calc_chain_from_rels(zin.read(item.filename)))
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


def run_osascript(script: str, args: list[str]) -> int:
    proc = subprocess.run(["osascript", "-", *args], input=script, text=True, check=False)
    return proc.returncode


PATH_CHECK_HELPER = """
on pathsMatch(actualPath, expectedPath)
    if actualPath is expectedPath then return true
    if ("/private" & actualPath) is expectedPath then return true
    if actualPath is ("/private" & expectedPath) then return true
    return false
end pathsMatch

on assertBookPath(wb, expectedPath)
    tell application "Microsoft Excel"
        set actualPath to full name of wb
    end tell
    if not my pathsMatch(actualPath, expectedPath) then
        error "Workbook path mismatch: expected " & expectedPath & ", got " & actualPath
    end if
end assertBookPath
"""


def close_verified_workbook(xlsx_path: Path) -> None:
    resolved = str(xlsx_path.resolve())
    script = (
        PATH_CHECK_HELPER
        + """
on run argv
    set expectedPath to item 1 of argv
    set fileName to item 2 of argv
    with timeout of 10 seconds
        tell application "Microsoft Excel"
            if exists workbook fileName then
                set wb to workbook fileName
                set actualPath to full name of wb
                if my pathsMatch(actualPath, expectedPath) then
                    close wb saving no
                end if
            end if
        end tell
    end timeout
end run
"""
    )
    run_osascript(script, [resolved, xlsx_path.name])


def roundtrip_single(xlsx_path: Path) -> int:
    resolved = str(xlsx_path.resolve())
    subprocess.run(["open", "-g", "-a", "Microsoft Excel", resolved], check=True)
    script = (
        PATH_CHECK_HELPER
        + """
on run argv
    set expectedPath to item 1 of argv
    set fileName to item 2 of argv
    with timeout of 25 seconds
        tell application "Microsoft Excel"
            repeat 80 times
                if exists workbook fileName then exit repeat
                delay 0.2
            end repeat
            if not (exists workbook fileName) then error "Workbook did not open within 16s"
            set wb to workbook fileName
            my assertBookPath(wb, expectedPath)
            save wb
            close wb saving no
        end tell
    end timeout
end run
"""
    )
    return run_osascript(script, [resolved, xlsx_path.name])


def main() -> int:
    run_id = secrets.token_hex(4)
    with tempfile.TemporaryDirectory(prefix=f"ooxml-probe-ext-{run_id}-") as tmp:
        tmp_dir = Path(tmp).resolve()
        # 源工作簿名不含连字符，避免对象模型写入外部公式时被解析为减号
        src = tmp_dir / f"probe{run_id}src.xlsx"
        dst = tmp_dir / f"probe{run_id}dst.xlsx"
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
                "xl/tables/table1.xml": TABLE1_2COL,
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

        try:
            # 1. 对象模型原生写入外部结构化引用并保存（保持源工作簿打开以建立有效 externalLink1）
            subprocess.run(["open", "-g", "-a", "Microsoft Excel", str(src)], check=True)
            subprocess.run(["open", "-g", "-a", "Microsoft Excel", str(dst)], check=True)
            write_script = (
                PATH_CHECK_HELPER
                + """
on run argv
    set srcPath to item 1 of argv
    set srcName to item 2 of argv
    set dstPath to item 3 of argv
    set dstName to item 4 of argv
    with timeout of 25 seconds
        tell application "Microsoft Excel"
            repeat 80 times
                if (exists workbook srcName) and (exists workbook dstName) then exit repeat
                delay 0.2
            end repeat
            if not (exists workbook srcName) or not (exists workbook dstName) then error "Workbooks did not open"
            set wbSrc to workbook srcName
            set wbDst to workbook dstName
            my assertBookPath(wbSrc, srcPath)
            my assertBookPath(wbDst, dstPath)
            set wsDst to worksheet 1 of wbDst
            set formula of range "B2" of wsDst to "=SUM(" & srcName & "!Table1[Amount])"
            set formula of range "B3" of wsDst to "=SUM(" & srcName & "!Table1[[#Data],[Amount]])"
            set formula of range "B4" of wsDst to "=SUM(" & srcName & "!Table1[[#Headers],[#Data],[Amount]:[Unit Price]])"
            save wbDst
            close wbDst saving no
        end tell
    end timeout
end run
"""
            )
            rc = run_osascript(write_script, [str(src), src.name, str(dst), dst.name])
            if rc != 0:
                return rc

            for ref in ("B2", "B3", "B4"):
                f, v = read_cell_xml(dst, ref)
                print(f"native {ref:4s} | xml_f={f!r} | v={v!r}")

            # 2. 在源工作簿保持打开状态下直读各类外部工作簿前缀 XML 形态
            ext_cases = [
                ("bang_table", "SUM([1]!Table1[Amount])"),
                ("no_bang_table", "SUM([1]Table1[Amount])"),
                ("quoted_bang_table", "SUM('[1]'!Table1[Amount])"),
                ("book_sheet_bang_table", "SUM([1]Sheet1!Table1[Amount])"),
                ("bang_table_range", "SUM([1]!Table1[Amount]:[1]!Table1[Unit Price])"),
            ]
            for label, formula in ext_cases:
                case_file = tmp_dir / f"probe{run_id}_{label}.xlsx"
                replace_sheet1_formula(dst, case_file, formula)
                rc = roundtrip_single(case_file)
                if rc != 0:
                    return rc
                f, v = read_cell_xml(case_file, "B2")
                print(f"ext    {label:22s} | xml_f={f!r} | v={v!r}")
        finally:
            close_verified_workbook(dst)
            close_verified_workbook(src)

        # 3. 独立单工作簿测试：本地工作表/3D 前缀（表外 D2）及表内省略表名（表内 C2 对照）
        local_cases = [
            ("local_sheet_table", "D2", "SUM(Sheet1!Table1[Amount])"),
            ("local_sheet2_table", "D2", "SUM(Sheet2!Table1[Amount])"),
            ("local_3d_table", "D2", "SUM(Sheet1:Sheet2!Table1[Amount])"),
            ("in_table_omitted_ctrl", "C2", "SUM([Amount])"),
            ("in_table_sheet_omitted", "C2", "SUM(Sheet1![Amount])"),
            ("in_table_headers_ctrl", "C2", "COUNTA([#Headers])"),
            ("in_table_sheet_headers", "C2", "COUNTA(Sheet1![#Headers])"),
        ]
        for label, cell_ref, formula in local_cases:
            local_file = tmp_dir / f"probe{run_id}_{label}.xlsx"
            c2 = f'<c r="C2"><f>{formula}</f></c>' if cell_ref == "C2" else '<c r="C2"><v>0</v></c>'
            d2 = f'<c r="D2"><f>{formula}</f></c>' if cell_ref == "D2" else ""
            local_sheet = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Amount</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Unit Price</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Calc</t></is></c>
    </row>
    <row r="2">
      <c r="A2"><v>10</v></c>
      <c r="B2"><v>25</v></c>
      {c2}
      {d2}
    </row>
    <row r="3">
      <c r="A3"><v>5</v></c>
      <c r="B3"><v>15</v></c>
      <c r="C3"><v>0</v></c>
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
                    "xl/tables/table1.xml": TABLE1_3COL,
                },
            )
            rc = roundtrip_single(local_file)
            if rc != 0:
                return rc
            f, v = read_cell_xml(local_file, cell_ref)
            print(f"local  {label:22s} ({cell_ref}) | xml_f={f!r} | v={v!r}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
