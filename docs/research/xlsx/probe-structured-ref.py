"""在 macOS Microsoft Excel 中通过脱敏最小工作簿 roundtrip 实测结构化引用列名转义与 XML 存储形态。

仅依赖 Python 标准库与本机 Microsoft Excel（open + osascript）；所有临时工作簿创建于系统
临时目录，重存完成后以 saving no 关闭，不修改仓库文件。运行方式：

    python3 docs/research/xlsx/probe-structured-ref.py
"""

from __future__ import annotations

import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

WORKBOOK = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""

WORKBOOK_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""

SHEET1_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"""

TABLE1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:I3" totalsRowShown="0">
  <autoFilter ref="A1:I3"/>
  <tableColumns count="9">
    <tableColumn id="1" name="Amount"/>
    <tableColumn id="2" name="Amount(+@)"/>
    <tableColumn id="3" name="A]@B"/>
    <tableColumn id="4" name="@Rate"/>
    <tableColumn id="5" name="@"/>
    <tableColumn id="6" name="#Count"/>
    <tableColumn id="7" name="Item #1"/>
    <tableColumn id="8" name="Price [USD]"/>
    <tableColumn id="9" name="Q1's"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"""

SHEET1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Amount</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Amount(+@)</t></is></c>
      <c r="C1" t="inlineStr"><is><t>A]@B</t></is></c>
      <c r="D1" t="inlineStr"><is><t>@Rate</t></is></c>
      <c r="E1" t="inlineStr"><is><t>@</t></is></c>
      <c r="F1" t="inlineStr"><is><t>#Count</t></is></c>
      <c r="G1" t="inlineStr"><is><t>Item #1</t></is></c>
      <c r="H1" t="inlineStr"><is><t>Price [USD]</t></is></c>
      <c r="I1" t="inlineStr"><is><t>Q1's</t></is></c>
    </row>
    <row r="2">
      <c r="A2"><v>10</v></c>
      <c r="B2"><v>20</v></c>
      <c r="C2"><v>30</v></c>
      <c r="D2"><v>40</v></c>
      <c r="E2"><v>99</v></c>
      <c r="F2"><v>50</v></c>
      <c r="G2"><v>60</v></c>
      <c r="H2"><v>70</v></c>
      <c r="I2"><v>80</v></c>
      <c r="J2"><f>Table1[@Amount]</f></c>
      <c r="K2"><f>Table1[@Rate]</f></c>
      <c r="L2"><f>Table1[@]</f></c>
    </row>
    <row r="3">
      <c r="A3"><v>1</v></c>
      <c r="B3"><v>2</v></c>
      <c r="C3"><v>3</v></c>
      <c r="D3"><v>4</v></c>
      <c r="E3"><v>9</v></c>
      <c r="F3"><v>5</v></c>
      <c r="G3"><v>6</v></c>
      <c r="H3"><v>7</v></c>
      <c r="I3"><v>8</v></c>
    </row>
    <row r="5">
      <c r="A5"><f>SUM(Table1[Amount])</f></c>
      <c r="B5"><f>SUM(Table1[Amount(+@)])</f></c>
      <c r="C5"><f>SUM(Table1[A']@B])</f></c>
      <c r="D5"><f>SUM(Table1['@Rate])</f></c>
      <c r="E5"><f>SUM(Table1['@])</f></c>
      <c r="F5"><f>SUM(Table1['#Count])</f></c>
      <c r="G5"><f>SUM(Table1[Item '#1])</f></c>
      <c r="H5"><f>SUM(Table1[Price '[USD']])</f></c>
      <c r="I5"><f>SUM(Table1[Q1''s])</f></c>
    </row>
    <row r="6">
      <c r="A6"><f>SUM(Table1[[#Data],[Amount(+@)]])</f></c>
      <c r="B6"><f>SUM(Table1[[#Data],['@Rate]])</f></c>
      <c r="C6"><f>SUM(Table1[[@Rate]:[@]])</f></c>
      <c r="D6"><f>SUM(Table1[])</f></c>
    </row>
  </sheetData>
  <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
</worksheet>"""


def main() -> int:
    with tempfile.TemporaryDirectory(prefix="ooxml-probe-sref-") as tmp:
        work = Path(tmp) / f"{Path(tmp).name}.xlsx"
        with zipfile.ZipFile(work, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", CONTENT_TYPES)
            zf.writestr("_rels/.rels", RELS)
            zf.writestr("xl/workbook.xml", WORKBOOK)
            zf.writestr("xl/_rels/workbook.xml.rels", WORKBOOK_RELS)
            zf.writestr("xl/worksheets/sheet1.xml", SHEET1)
            zf.writestr("xl/worksheets/_rels/sheet1.xml.rels", SHEET1_RELS)
            zf.writestr("xl/tables/table1.xml", TABLE1)

        subprocess.run(["open", "-g", "-a", "Microsoft Excel", str(work)], check=True)
        script = f'''
with timeout of 25 seconds
    tell application "Microsoft Excel"
        repeat 80 times
            if exists workbook "{work.name}" then exit repeat
            delay 0.2
        end repeat
        if not (exists workbook "{work.name}") then error "Workbook did not open within 16s"
        set wb to workbook "{work.name}"
        set ws to worksheet 1 of wb
        set formula of range "M2" of ws to "=Table1[@Amount]*2"
        set formula of range "N2" of ws to "=SUM(Table1[@[Amount]:[Item '#1]])"
        set formula of range "O2" of ws to "=SUM(Table1[@])"
        save wb
        close wb saving no
    end tell
end timeout
'''
        proc = subprocess.run(["osascript", "-"], input=script, text=True, check=False)
        if proc.returncode != 0:
            return proc.returncode

        with zipfile.ZipFile(work) as zf:
            root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
            for cell in root.iter():
                if cell.tag.endswith("}c"):
                    ref = cell.attrib.get("r", "")
                    formula = next((x.text for x in cell if x.tag.endswith("}f")), None)
                    val = next((x.text for x in cell if x.tag.endswith("}v")), None)
                    if formula is not None:
                        print(f"{ref:4s} | xml_f={formula!r} | v={val!r}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
