# 工作表其余常用区块

`<protectedRanges>`、顶层 `<sortState>`、`<phoneticPr>`、`<printOptions>`、`<rowBreaks>` / `<colBreaks>` 与 `<ignoredErrors>` 经 Excel 打开并原位重存后均完整保留；含传统批注的工作表由 Excel 原生写出 Transitional 专属的 `<legacyDrawing r:id="..."/>` 指向 `vmlDrawing*.vml`。

## 规范

ECMA-376 Part 1 §18.3.1 定义的各区块关键约束及 Strict / Transitional 差异如下：

| 元素 | 规范章节 | 关键约束与 Strict / Transitional 差异 |
| --- | --- | --- |
| `<protectedRanges>` / `<protectedRange>` | §18.3.1.72 / §18.3.1.71 | 容器至少包含 1 条 `<protectedRange>`；必填 `sqref`（`ST_Sqref`）与 `name`（`ST_Xstring`）；Transitional 支持旧式 `password`（`ST_UnsignedShortHex`）与 `securityDescriptor` 属性，Strict 仅保留子元素 `<securityDescriptor>`（0..unbounded）与强哈希属性（`algorithmName` / `hashValue` / `saltValue` / `spinCount`） |
| 顶层 `<sortState>` | §18.3.1.92 | 与 `<autoFilter>` 内 `<sortState>` 共用 `CT_SortState`，支持不启用 AutoFilter 时的独立工作表排序状态 |
| 顶层 `<phoneticPr>` | §18.4.3 | 与 `CT_Rst` 共用 `CT_PhoneticPr`（必填 `fontId`，可选 `type`、`alignment`） |
| `<printOptions>` | §18.3.1.70 | 全为可选布尔属性：`horizontalCentered`、`verticalCentered`、`headings`、`gridLines`、`gridLinesSet` |
| `<rowBreaks>` / `<colBreaks>` / `<brk>` | §18.3.1.74 / §18.3.1.14 / §18.3.1.3 | 容器可选 `count`、`manualBreakCount`，含 0..unbounded 个 `<brk>`（可选 `id`、`min`、`max`、`man`、`pt`） |
| `<ignoredErrors>` / `<ignoredError>` | §18.3.1.52 / §18.3.1.51 | 容器至少包含 1 条 `<ignoredError>`（必填 `sqref` 与 9 个可选布尔错误开关），末尾可选 `<extLst>` |
| `<drawing>` / `<legacyDrawing>` / `<legacyDrawingHF>` / `<picture>` | §18.3.1.36 / §18.3.1.53 / §18.3.1.54 / §18.3.1.67 | 均只包含必填 `r:id` 属性；其中 `<legacyDrawing>` 与 `<legacyDrawingHF>` 仅存在于 Transitional XSD |

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[批注与汇总表格样张](../../../../packages/xlsx/tests/fixtures/excel-native/tables/comments-and-totals.xlsx)中，Excel 为含传统批注的工作表写出 `<legacyDrawing r:id="rId1"/>`（指向 `../drawings/vmlDrawing1.vml`），位于 `<pageMargins>` 之后、`<tableParts>` 之前。

### 边界输入读取与重存

[打印分页与保护区域重存样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/print-breaks-and-ranges.xlsx)的输入包含以下 6 个区块：

- `<protectedRanges>`（`sqref="A1:B4" name="EditableArea"`）
- 顶层 `<sortState ref="A2:A4"><sortCondition ref="A2:A4" descending="1"/></sortState>`
- `<printOptions horizontalCentered="1" verticalCentered="1" headings="1" gridLines="1"/>`
- `<rowBreaks count="1" manualBreakCount="1"><brk id="2" max="16383" man="1"/></rowBreaks>`
- `<colBreaks count="1" manualBreakCount="1"><brk id="1" max="1048575" man="1"/></colBreaks>`
- `<ignoredErrors><ignoredError sqref="A2" numberStoredAsText="1"/></ignoredErrors>`

Excel 无修复弹窗打开，正常读出 `A2 = "00123"`，原位重存后完整保留全部 6 个区块及顶层 `<phoneticPr fontId="18" type="noConversion"/>`。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、含密码哈希的 `<protectedRange>`、`<legacyDrawingHF>` 与 `<picture>` 背景图的原生写出及重存行为均未实测。
