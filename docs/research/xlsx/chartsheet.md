# 图表工作表（`xl/chartsheets/sheet*.xml`）

图表工作表在 `xl/workbook.xml` 的 `<sheets>` 中与普通工作表共用 `<sheet>` 声明，区别在于 `xl/_rels/workbook.xml.rels` 中的关系类型为 `chartsheet`。根元素 `<chartsheet>` 要求 `<sheetViews>` 与 `<drawing>` 必填；Excel for Mac 在自定义页面设置时会在 `<pageSetup>` 中写出 `horizontalDpi="0"` 与 `verticalDpi="0"`，符合 `xsd:unsignedInt` 定义。

## 规范

依据 ECMA-376 Part 1 §12.3.2（Chartsheet Part）、§18.3.1.12（`CT_Chartsheet`）、§18.3.1.82（`CT_ChartsheetPr`）、§18.3.1.87（`CT_ChartsheetView`）、§18.3.1.85（`CT_ChartsheetProtection`）与 §18.3.1.63（`CT_CsPageSetup`）：

- **与普通工作表的区分**：图表工作表在 `xl/workbook.xml` 的 `<sheets>` 中与普通工作表共享 `<sheet name="..." sheetId="..." r:id="..."/>` 声明，其在 `xl/_rels/workbook.xml.rels` 中的关系类型为 `chartsheet`：
  - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet`；
  - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/chartsheet`。
- **`CT_Chartsheet` 必填与顺序约束**：
  - 根元素 `<chartsheet>` 必须按 XSD 顺序包含：`sheetPr?` → `sheetViews`（必填，至少 1 个 `<sheetView workbookViewId="..."/>`）→ `sheetProtection?` → `customSheetViews?` → `pageMargins?` → `pageSetup?`（`CT_CsPageSetup`）→ `headerFooter?` → `drawing`（必填，`<drawing r:id="..."/>`）→（仅 Transitional：`legacyDrawing?` → `legacyDrawingHF?`）→ `drawingHF?` → `picture?` → `webPublishItems?` → `extLst?`。
  - `CT_CsPageSetup` 的 `horizontalDpi`、`verticalDpi` 类型为 `xsd:unsignedInt`（允许 `0`）。
  - Strict 规范移除了 `<legacyDrawing>`、`<legacyDrawingHF>` 与 `<sheetProtection password="..."/>` 旧式属性。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

- **[工作表与图表工作表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx)（默认图表工作表 `ChartTab`）**：
  - 写出 `<sheetPr/>`、`<sheetViews><sheetView tabSelected="1" zoomScale="143" workbookViewId="0" zoomToFit="1"/></sheetViews>`、`<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>` 与 `<drawing r:id="rId1"/>`（`rId1` 在 `xl/chartsheets/_rels/sheet1.xml.rels` 中指向 `../drawings/drawing1.xml`）。
- **[图表工作表样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-sheet.xlsx)（自定义页面设置与页眉）**：
  - 设置横向打印、黑白、草稿模式与居中页眉 `"Chart Header"` 并保存后，写出：
    - `<pageSetup paperSize="9" orientation="landscape" blackAndWhite="1" draft="1" horizontalDpi="0" verticalDpi="0"/>`（实测 `horizontalDpi`/`verticalDpi` 可为 `0`）；
    - `<headerFooter><oddHeader>&amp;CChart Header</oddHeader></headerFooter>`。

自定义视图中的页面设置与页眉见[自定义视图实测](custom-views.md)。

## 未实测范围

以下分支仅核对 ECMA-376 Part 1 §18.3.1 XSD，未在 Excel for Mac 触发保存验证，且未覆盖 Windows Excel、Excel for the Web 与边界输入重存：

- Strict 命名空间（`http://purl.oclc.org/ooxml/spreadsheetml/main`）图表工作表保存输出；
- `<sheetPr published="0" codeName="..."><tabColor .../></sheetPr>`；
- `<sheetProtection>`（`algorithmName`/`hashValue`/`saltValue`/`spinCount`/`content`/`objects` 及 Transitional 旧式 `password`）；
- `<legacyDrawing>`、`<legacyDrawingHF>`、`<picture>`、`<drawingHF>` 与 `<webPublishItems>`。
