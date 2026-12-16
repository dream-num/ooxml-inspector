# DrawingML 主题 Part（`xl/theme/theme*.xml`）

- 对应规范：ECMA-376 Part 1 §14.2.7（Theme Part）、§20.1.6.9（`CT_OfficeStyleSheet`）、§20.1.6.10（`CT_BaseStyles`）、§20.1.6.2（`CT_ColorScheme`）、§20.1.4.1.18（`CT_FontScheme`）、§20.1.4.1.14（`CT_StyleMatrix`）、§20.1.2.3（`EG_ColorChoice` / `EG_ColorTransform`）
- 实测环境：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- 黄金样张：`packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx`（内置真实 Excel 保存的 `xl/theme/theme1.xml`）

## 1. 规范定义摘要

1. **命名空间与关系**：
   - 工作簿 `xl/_rels/workbook.xml.rels` 中关系类型为 `theme`（Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme`；Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/theme`）。
   - 根元素 `<a:theme>` 命名空间：Transitional `http://schemas.openxmlformats.org/drawingml/2006/main`；Strict `http://purl.oclc.org/ooxml/drawingml/main`。
2. **`CT_OfficeStyleSheet` 必填与顺序约束**：
   - 子元素严格按序：`themeElements`（必填）→ `objectDefaults?` → `extraClrSchemeLst?` → `custClrLst?` → `extLst?`。
   - `themeElements` 必填且按序包含 `clrScheme` → `fontScheme` → `fmtScheme` → `extLst?`。
   - `clrScheme` 必须按序声明 12 个颜色槽位：`dk1`、`lt1`、`dk2`、`lt2`、`accent1`..`accent6`、`hlink`、`folHlink`。
   - `fontScheme` 必须包含 `majorFont` 与 `minorFont`，各自按序包含必填 `latin`、`ea`、`cs` 及 0..n 个 `<a:font script="..." typeface="..."/>`。
   - `fmtScheme` 必须包含 `fillStyleLst`、`lnStyleLst`、`effectStyleLst`、`bgFillStyleLst`，每项列表在 XSD 中均要求至少 3 个元素（`minOccurs="3"`）。
3. **Strict 与 Transitional 百分比差异**：
   - Transitional `ST_*Percentage` 为 `ST_*PercentageDecimal`（1/1000 百分点整数，如 `50000`）与 `s:ST_*Percentage`（带 `%` 字符串，如 `"50%"`）的联合；
   - Strict `ST_*Percentage` 移除整数形式，仅允许带 `%` 字符串。

## 2. 真机 Excel 实测观察（`excel-native/workbook/sheets-and-chart-tabs.xlsx`）

Mac Excel `16.115.3` 默认写出的 `xl/theme/theme1.xml`：
1. 根元素 `<a:theme name="Office 主题​​">`（随系统语言本地化），`clrScheme name="Office"` 中 `dk1`/`lt1` 采用 `<a:sysClr val="windowText" lastClr="000000"/>` / `<a:sysClr val="window" lastClr="FFFFFF"/>`，其余 10 个槽位采用 `<a:srgbClr val="RRGGBB"/>`（Office 2023+ 新默认配色：`accent1="156082"` 等）。
2. `fontScheme name="Office"` 中 `majorFont.latin` 为 `Aptos Display`（带 20 位十六进制 `panose="02110004020202020204"`），`minorFont.latin` 为 `Aptos Narrow`，`<a:ea typeface=""/>` 与 `<a:cs typeface=""/>` 为空字符串，并附带 49 条按书写系统区分的 `<a:font script="..." typeface="..."/>`（如 `Hans` → `等线 Light` / `等线`）。
3. `fmtScheme name="Office"` 包含 3 项 `fillStyleLst`、3 项 `lnStyleLst`、3 项 `effectStyleLst` 与 3 项 `bgFillStyleLst`，内部颜色变换采用 Transitional 整数形式（如 `<a:lumMod val="110000"/>`、`<a:tint val="67000"/>`）。
4. 根下还包含 `<a:objectDefaults>`、空 `<a:extraClrSchemeLst/>` 与 `<a:extLst>`（含 `thm15:themeFamily` 扩展）。

## 3. 未实测项

以下分支已按 ECMA-376 Part 1 §20.1 XSD 实现并通过合成单元测试覆盖，但未在真机 Mac Excel 中独立触发保存验证：
- Strict 命名空间（`http://purl.oclc.org/ooxml/drawingml/main`）与带 `%` 后缀百分比字面量的真机保存输出；
- `scrgbClr`、`hslClr`、`prstClr` 颜色变体及除 `tint`/`shade`/`alpha`/`lumMod`/`satMod` 外的其余颜色变换；
- 非空 `<a:extraClrSchemeLst>`（含 `<a:clrMap>`）与 `<a:custClrLst>`；
- `CT_TextFont` 的 `pitchFamily` 与 `charset` 显式属性。
