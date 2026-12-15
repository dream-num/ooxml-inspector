# SpreadsheetML `<mergeCells>` 规范与 Excel 实测记录

本文档记录工作表合并单元格（`<mergeCells>` / `<mergeCell>`）相关的 ECMA-376 规范条款、`[MS-OI29500]` 实现说明与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、重叠合并区域或倒置坐标（如 `C3:A1`）触发修复弹窗的具体细节、单格合并 `<mergeCell ref="B2"/>` 在 Excel 中的重存行为。

---

## 1. 元素位置与属性定义

### 规范条款
- **ECMA-376 Part 1 §18.3.1.99（`worksheet`）与 §18.3.1.55（`mergeCells`，`CT_MergeCells`）**：
  - `<mergeCells>` 是 `<worksheet>` 的**可选**子元素（`minOccurs="0"`）。
  - 可选属性：`count`（`xsd:unsignedInt`），声明子元素数量。
  - 子元素：按顺序包含 1 个或多个 `<mergeCell>`（XSD 中 `minOccurs="1"`，`maxOccurs="unbounded"`）。
- **ECMA-376 Part 1 §18.3.1.54（`mergeCell`，`CT_MergeCell`）**：
  - 必填属性：`ref`（类型 `ST_Ref`，ECMA-376 Part 1 §18.18.62），标识合并区域矩形（如 `A1:C1`、`C3:E5`）。
  - 合并区域的显示内容保存在左上角单元格中。
- **`[MS-OI29500]`（针对 Part 1 §18.18.62 `ST_Ref`）**：
  - 区域两端满足左上角行列号不大于右下角行列号（`startRow <= endRow` 且 `startCol <= endCol`）。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）

1. **无合并单元格的工作表**：
   Excel 完全**省略 `<mergeCells>` 元素**。

2. **包含横向（`A1:C1`）、纵向（`A3:A5`）与二维块（`C3:E5`，带加粗与底色）合并的工作表**：
   Excel 实际写出的 `<sheetData>` 与 `<mergeCells>` 片段：
   ```xml
   <sheetData>
     <row r="1" spans="1:5"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="1"/><c r="C1" s="1"/></row>
     <row r="3" spans="1:5"><c r="A3" s="1" t="s"><v>1</v></c><c r="C3" s="2" t="s"><v>2</v></c><c r="D3" s="2"/><c r="E3" s="2"/></row>
     <row r="4" spans="1:5"><c r="A4" s="1"/><c r="C4" s="2"/><c r="D4" s="2"/><c r="E4" s="2"/></row>
     <row r="5" spans="1:5"><c r="A5" s="1"/><c r="C5" s="2"/><c r="D5" s="2"/><c r="E5" s="2"/></row>
   </sheetData>
   <mergeCells count="3"><mergeCell ref="A1:C1"/><mergeCell ref="A3:A5"/><mergeCell ref="C3:E5"/></mergeCells>
   ```
   观察到的关键事实：
   - 写出 `<mergeCells count="3">` 及按顺序排列的 `<mergeCell ref="..."/>`。
   - 合并区域的值仅存于左上角单元格（`A1`、`A3`、`C3`），其余被合并单元格以自闭合 `<c r="..." s="..."/>` 形式保留样式索引（用于边框/底色渲染）。

---

## 3. `count` 省略、失配与小写坐标的读取和重存行为

### Excel 实测（Mac Excel `16.115.3`）

构造 3 组边界输入，用 Excel 打开读取各单元格的 `merge cells` 与 `merge area`，并对独立副本执行原位重存：

| 输入 XML | 打开结果 | Excel 读出合并状态与 `merge area` | 原位重存写出的 `<mergeCells>` |
| --- | --- | --- | --- |
| 省略 `count`：`<mergeCells><mergeCell ref="A1:C1"/><mergeCell ref="C3:D4"/></mergeCells>` | 无报错正常打开 | `A1` → `true` / `$A$1:$C$1`；`C3` → `true` / `$C$3:$D$4` | `<mergeCells count="2"><mergeCell ref="A1:C1"/><mergeCell ref="C3:D4"/></mergeCells>` |
| `count` 失配：`<mergeCells count="99"><mergeCell ref="A1:B1"/><mergeCell ref="A2:C2"/></mergeCells>` | 无报错正常打开 | `A1` → `true` / `$A$1:$B$1`；`A2` → `true` / `$A$2:$C$2` | `<mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="A2:C2"/></mergeCells>` |
| 小写列字母：`<mergeCells count="1"><mergeCell ref="a1:b1"/></mergeCells>` | 无报错正常打开 | `A1` → `true` / `$A$1:$B$1` | `<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>` |

结论：
1. Excel 以实际 `<mergeCell>` 子元素列表为准，不因 `count` 省略或与子节点数不一致而拒绝读取；重存时统一补写与实际子元素数一致的 `count`。
2. `<mergeCell ref="..."/>` 读取时接受小写列字母，重存时规范化为大写；同时 Excel 在重存时会自动为合并区域内的非左上角单元格补齐 `<c r="..." s="..."/>` 节点。
