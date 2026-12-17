# 工作表合并单元格（`<mergeCells>`）

Excel 读取合并区域时以实际 `<mergeCell>` 子元素列表为准，接受省略或失配的 `count` 与小写列字母；原位重存时补齐正确的 `count`、将坐标规范化为大写，并为合并区域内的非左上角单元格补写 `<c>` 节点。

## 规范

- **ECMA-376 Part 1 §18.3.1.99、§18.3.1.55（`CT_MergeCells`）**：`<mergeCells>` 是 `<worksheet>` 的可选子元素（`minOccurs="0"`），含可选属性 `count`（`xsd:unsignedInt`），按序包含 1 个或多个 `<mergeCell>`（XSD 约束 `minOccurs="1"`、`maxOccurs="unbounded"`）。
- **ECMA-376 Part 1 §18.3.1.54（`CT_MergeCell`）、§18.18.62（`ST_Ref`）**：`<mergeCell>` 含必填属性 `ref`（`ST_Ref`，如 `A1:C1`、`C3:E5`）。合并区域的显示内容保存在左上角单元格中。
- **`[MS-OI29500]`（针对 Part 1 §18.18.62）**：区域两端须满足左上角行列号不大于右下角行列号（`startRow <= endRow` 且 `startCol <= endCol`）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[合并单元格样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/merged-cells.xlsx)包含两张工作表：无合并单元格的工作表完全省略 `<mergeCells>`；包含横向（`A1:C1`）、纵向（`A3:A5`）与二维块（`C3:E5`，带加粗与底色）的工作表写出以下片段：

```xml
<sheetData>
  <row r="1" spans="1:5"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="1"/><c r="C1" s="1"/></row>
  <row r="3" spans="1:5"><c r="A3" s="1" t="s"><v>1</v></c><c r="C3" s="2" t="s"><v>2</v></c><c r="D3" s="2"/><c r="E3" s="2"/></row>
  <row r="4" spans="1:5"><c r="A4" s="1"/><c r="C4" s="2"/><c r="D4" s="2"/><c r="E4" s="2"/></row>
  <row r="5" spans="1:5"><c r="A5" s="1"/><c r="C5" s="2"/><c r="D5" s="2"/><c r="E5" s="2"/></row>
</sheetData>
<mergeCells count="3"><mergeCell ref="A1:C1"/><mergeCell ref="A3:A5"/><mergeCell ref="C3:E5"/></mergeCells>
```

- 按声明顺序写出 `<mergeCells count="3">` 与各 `<mergeCell ref="..."/>`。
- 合并区域的值仅保存在左上角单元格（`A1`、`A3`、`C3`），其余被合并单元格以自闭合 `<c r="..." s="..."/>` 保留样式索引。

### 边界输入读取与重存

构造 3 组边界输入，用 Excel 打开读取各单元格的 `merge cells` 与 `merge area`，并对独立副本原位重存：

| 输入 XML | 打开结果 | Excel 对象读数（`merge cells` / `merge area`） | 重存后的 `<mergeCells>` |
| --- | --- | --- | --- |
| `<mergeCells><mergeCell ref="A1:C1"/><mergeCell ref="C3:D4"/></mergeCells>`（省略 `count`） | 无弹窗打开 | `A1`: `true` / `$A$1:$C$1`；`C3`: `true` / `$C$3:$D$4` | `<mergeCells count="2"><mergeCell ref="A1:C1"/><mergeCell ref="C3:D4"/></mergeCells>` |
| `<mergeCells count="99"><mergeCell ref="A1:B1"/><mergeCell ref="A2:C2"/></mergeCells>`（`count` 失配） | 无弹窗打开 | `A1`: `true` / `$A$1:$B$1`；`A2`: `true` / `$A$2:$C$2` | `<mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="A2:C2"/></mergeCells>` |
| `<mergeCells count="1"><mergeCell ref="a1:b1"/></mergeCells>`（小写列字母） | 无弹窗打开 | `A1`: `true` / `$A$1:$B$1` | `<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>` |

重存时除补齐与子元素数一致的 `count` 和将列字母转为大写外，Excel 还会为合并区域内缺失的非左上角单元格补齐 `<c r="..." s="..."/>` 节点。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、重叠合并区域或倒置坐标（如 `C3:A1`）触发修复弹窗的细节，以及单格合并 `<mergeCell ref="B2"/>` 的重存行为均未实测。
