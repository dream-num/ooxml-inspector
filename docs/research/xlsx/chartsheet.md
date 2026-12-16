# 图表工作表 Part（`xl/chartsheets/sheet*.xml`）

- 对应规范：ECMA-376 Part 1 §12.3.2（Chartsheet Part）、§18.3.1.12（`CT_Chartsheet`）、§18.3.1.82（`CT_ChartsheetPr`）、§18.3.1.87（`CT_ChartsheetView`）、§18.3.1.85（`CT_ChartsheetProtection`）、§18.3.1.63（`CT_CsPageSetup`）
- 实测环境：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- 黄金样张：`packages/xlsx/tests/fixtures/workbook-sheets-excel.xlsx`、`packages/xlsx/tests/fixtures/chartsheet-excel.xlsx`

## 1. 规范定义摘要

1. **与普通工作表的区分**：
   - 图表工作表在 `xl/workbook.xml` 的 `<sheets>` 中与普通工作表共享 `<sheet name="..." sheetId="..." r:id="..."/>` 声明，但其在 `xl/_rels/workbook.xml.rels` 中的关系类型为 `chartsheet`（Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet`；Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/chartsheet`）。
   - 在 Facade 中，`FWorkbook.tabs` 与 `FWorkbook.sheets()` / `sheet()` / `sheetAt()` / `activeSheet()` 共享 `<sheets>` 原始顺序与 `tabIndex`（即 `activeTab` / `localSheetId` 坐标系）；普通工作表与图表工作表分别通过过滤投影 `FWorkbook.worksheets()` 与 `FWorkbook.chartsheets()` 访问，图表工作表实体为 `FChartsheet`（`kind: 'chartsheet'`，底层忠实模型位于 `cs.parts.chartsheet: ChartsheetPart`）。
2. **`CT_Chartsheet` 必填与顺序约束**：
   - 根元素 `<chartsheet>` 必须按 XSD 顺序包含：`sheetPr?` → `sheetViews`（必填，至少 1 个 `<sheetView workbookViewId="..."/>`）→ `sheetProtection?` → `customSheetViews?` → `pageMargins?` → `pageSetup?`（`CT_CsPageSetup`）→ `headerFooter?` → `drawing`（必填，`<drawing r:id="..."/>`）→（仅 Transitional：`legacyDrawing?` → `legacyDrawingHF?`）→ `drawingHF?` → `picture?` → `webPublishItems?` → `extLst?`。
   - Strict 规范移除了 `<legacyDrawing>`、`<legacyDrawingHF>` 与 `<sheetProtection password="..."/>` 旧式属性。

## 2. 真机 Excel 实测观察

1. **`workbook-sheets-excel.xlsx`（默认图表工作表 `ChartTab`）**：
   - Excel 保存写出 `<sheetPr/>`、`<sheetViews><sheetView tabSelected="1" zoomScale="143" workbookViewId="0" zoomToFit="1"/></sheetViews>`、`<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>` 与 `<drawing r:id="rId1"/>`（`rId1` 在 `xl/chartsheets/_rels/sheet1.xml.rels` 中指向 `../drawings/drawing1.xml`）。
2. **`chartsheet-excel.xlsx`（自定义页面设置与页眉）**：
   - 设置横向打印、黑白、草稿模式与居中页眉 `"Chart Header"` 并保存后，Excel 写出：
     - `<pageSetup paperSize="9" orientation="landscape" blackAndWhite="1" draft="1" horizontalDpi="0" verticalDpi="0"/>`（实测 `horizontalDpi`/`verticalDpi` 可为 `0`，因此解析器按 `xsd:unsignedInt` 接受 `0`）；
     - `<headerFooter><oddHeader>&amp;CChart Header</oddHeader></headerFooter>`。

## 3. 未实测项

以下分支已按 ECMA-376 Part 1 §18.3.1 XSD 实现并通过合成单元测试覆盖，但未在真机 Mac Excel 中触发保存验证：
- Strict 命名空间（`http://purl.oclc.org/ooxml/spreadsheetml/main`）图表工作表保存输出；
- `<sheetPr published="0" codeName="..."><tabColor .../></sheetPr>`；
- `<sheetProtection>`（`algorithmName`/`hashValue`/`saltValue`/`spinCount`/`content`/`objects` 及 Transitional 旧式 `password`）；
- `<legacyDrawing>`、`<legacyDrawingHF>`、`<picture>`、`<customSheetViews>`、`<drawingHF>` 与 `<webPublishItems>`。
