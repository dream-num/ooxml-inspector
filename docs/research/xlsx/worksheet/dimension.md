# SpreadsheetML `<dimension>` 规范与 Excel 实测记录

本文档记录工作表使用范围声明 `<dimension>` 相关的 ECMA-376 规范条款、`[MS-OI29500]` 实现说明与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、非法/倒置范围（如 `C5:A1`）触发修复弹窗的具体细节、超大图纸/大行列上限（`XFD1048576`）边界。

---

## 1. 元素位置与属性定义

### 规范条款
- **ECMA-376 Part 1 §18.3.1.99（`worksheet`）与 §18.3.1.35（`dimension`，`CT_SheetDimension`）**：
  - `<dimension>` 是 `<worksheet>` 的**可选**子元素（`minOccurs="0"`），用于声明工作表已使用区域的边界矩形（包含数据、公式或样式单元格）。
  - 必填属性：`ref`（类型 `ST_Ref`）。
- **ECMA-376 Part 1 §18.18.62（`ST_Ref`）**：
  - 表示单个单元格坐标（如 `A1`）或冒号分隔的矩形区域（如 `A1:D10`），不支持整行/整列引用（如 `1:1`、`A:A`）。
- **`[MS-OI29500]`（针对 Part 1 §18.18.62 `ST_Ref`）**：
  - 区域两端需满足左上角行列号不大于右下角行列号（`startRow <= endRow` 且 `startCol <= endCol`）。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）

在 4 张不同内容的工作表上执行保存后，观察 Excel 实际写出的 `<dimension>` 与 `<sheetData>`：

| 工作表场景 | Excel 对象模型 `used range` | Excel 实际写出的 `<dimension>` | 说明 |
| --- | --- | --- | --- |
| 空工作表（无任何单元格与样式） | `$A$1` | `<dimension ref="A1"/>` | 同时写出自闭合 `<sheetData/>` |
| 仅单个非 `A1` 单元格（`C4 = 42`） | `$C$4` | `<dimension ref="C4"/>` | 单格时不写冒号后缀（不写 `C4:C4`） |
| 稀疏多格（`B2 = 10`、`E7 = 20`） | `$B$2:$E$7` | `<dimension ref="B2:E7"/>` | 紧贴实际有内容单元格的最小外接矩形，不强制从 `A1` 起算 |
| 含合并单元格与纯样式空单元格（`B2 = "Title"`、合并 `B2:D3`、加粗空单元格 `F5`） | `$B$2:$F$5` | `<dimension ref="B2:F5"/>` | `<sheetData>` 写出 `B2:D3` 的带样式单元格与 `<c r="F5" s="2"/>`，`<dimension>` 覆盖到 `F5` |

---

## 3. 省略、失配与格式变体的读取和重存行为

### Excel 实测（Mac Excel `16.115.3`）

构造 5 组边界输入，用 Excel 打开读取对象模型 `used range`，并对独立副本执行原位重存：

| 输入 XML | 打开结果 | Excel 读出 `used range` | 原位重存写出的 `<dimension>` |
| --- | --- | --- | --- |
| 省略 `<dimension>`（实际单元格 `B2`、`D5`） | 无报错正常打开 | `$B$2:$D$5` | `<dimension ref="B2:D5"/>` |
| 声明偏小：`<dimension ref="A1"/>`（实际单元格 `B2`、`D5`） | 无报错正常打开 | `$B$2:$D$5` | `<dimension ref="B2:D5"/>` |
| 声明偏大：`<dimension ref="A1:Z100"/>`（实际仅 `B2`） | 无报错正常打开 | `$B$2` | `<dimension ref="B2"/>` |
| 单格冒号写法：`<dimension ref="C4:C4"/>`（实际 `C4`） | 无报错正常打开 | `$C$4` | `<dimension ref="C4"/>` |
| 小写列字母：`<dimension ref="a1:c2"/>`（实际 `A1`、`C2`） | 无报错正常打开 | `$A$1:$C$2` | `<dimension ref="A1:C2"/>` |

结论：
1. `<dimension>` 在规范中是可选元素，实际文件中可能缺失，也可能与 `<sheetData>` 真实边界不一致（例如流式导出库常见固定写 `A1` 或不写 `<dimension>`）。
2. Excel 读取时会按实际单元格重新确定 `used range`，并在重存时将 `<dimension>` 规范化为大写、单格无冒号的最小外接矩形。
3. 读取时同时接受单格冒号形式（`C4:C4`）与小写列字母（`a1:c2`）。
