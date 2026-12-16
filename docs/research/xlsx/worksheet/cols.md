# SpreadsheetML `<cols>` / `<col>` 规范与 Excel 实测记录

本文档记录工作表列定义（`<cols>` / `<col>`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、`phonetic="1"` 与列分组折叠态 `collapsed="1"` 的原生写出。两个 `<col>` 区间交叠时的样式读数见[交叠列对照](../styles/coordinate-boundaries.md)。

---

## 1. 元素位置与属性定义

### 规范条款
- **ECMA-376 Part 1 §18.3.1.99（`worksheet`）与 §18.3.1.17（`cols`，`CT_Cols`）**：
  - `<cols>` 是 `<worksheet>` 的**可选且可重复**子元素（XSD `minOccurs="0"`，`maxOccurs="unbounded"`），位于 `<sheetFormatPr>` 之后、`<sheetData>` 之前。
  - 每个 `<cols>` 内包含 1 个或多个 `<col>`（`minOccurs="1"`，`maxOccurs="unbounded"`）。
- **ECMA-376 Part 1 §18.3.1.13（`col`，`CT_Col`）**：

| 属性 | 类型 | 是否必填 | 规范默认值 | 说明 |
| --- | --- | --- | --- | --- |
| `min` | `xsd:unsignedInt` | 必填 | 无 | 生效起始列号（1-based，`1` 对应 `A` 列） |
| `max` | `xsd:unsignedInt` | 必填 | 无 | 生效结束列号（1-based，闭区间，需满足 `min <= max`） |
| `width` | `xsd:double` | 可选 | 无（省略） | 列宽（以常规字体最大数字字符宽度计，含边距补偿） |
| `style` | `xsd:unsignedInt` | 可选 | `0`（省略时无显式列样式） | 应用于该列范围的默认 `cellXfs` 样式索引 |
| `hidden` | `xsd:boolean` | 可选 | `false` | 列是否隐藏 |
| `bestFit` | `xsd:boolean` | 可选 | `false` | 是否为自适应列宽（AutoFit） |
| `customWidth` | `xsd:boolean` | 可选 | `false` | 是否显式设置了自定义列宽 |
| `phonetic` | `xsd:boolean` | 可选 | `false` | 是否显示拼音注音信息 |
| `outlineLevel` | `xsd:unsignedByte` | 可选 | `0` | 列分级大纲层级（`0`–`7`） |
| `collapsed` | `xsd:boolean` | 可选 | `false` | 该列所属大纲组是否折叠 |

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）

1. **未修改任何列属性的空白表**：
   Excel 完全**省略 `<cols>` 元素**。

2. **包含自定义列宽、合并相邻列、隐藏列、AutoFit、列分组与整列样式的工作表**：
   对列 `A` 设宽 `25`、`B:C` 设宽 `18`、`D` 隐藏、`E` 执行 `autofit`、`F:G` 分组、`H` 设整列加粗后，Excel 实际写出的 `<cols>`：
   ```xml
   <cols>
     <col min="1" max="1" width="25.83203125" customWidth="1"/>
     <col min="2" max="3" width="18.83203125" customWidth="1"/>
     <col min="4" max="4" width="0" hidden="1" customWidth="1"/>
     <col min="5" max="5" width="27" bestFit="1" customWidth="1"/>
     <col min="6" max="7" width="10.83203125" outlineLevel="1"/>
     <col min="8" max="8" width="10.83203125" style="1"/>
   </cols>
   ```
   观察到的关键事实：
   - 相邻且属性完全一致的列（如 `B:C`、`F:G`）合并为单条 `<col min="..." max="..."/>`。
   - 手动设置列宽（`25`、`18`）时，Excel 写出的 `width` 含约 `0.83203125` 的边距补偿（`25.83203125`、`18.83203125`），并附带 `customWidth="1"`。
   - 隐藏列（`D`）写出 `width="0" hidden="1" customWidth="1"`。
   - AutoFit 列（`E`）同时写出 `bestFit="1"` 与 `customWidth="1"`。
   - 仅设列分组（`F:G`）或仅设整列样式（`H`）而未改宽度时，Excel 仍写出默认 `width="10.83203125"`，但**不写 `customWidth="1"`**。

---

## 3. 多个 `<cols>` 块与省略 `customWidth` 的读取和重存行为

### Excel 实测（Mac Excel `16.115.3`）

输入 XML 包含两个独立的 `<cols>` 块，且第二个 `<col>` 省略 `customWidth`：
```xml
<cols><col min="1" max="1" width="20" customWidth="1"/></cols>
<cols><col min="2" max="2" width="30"/></cols>
```
实测结果：
- **打开**：无报错正常打开。
- **Excel 对象模型读数**：`column 1` 宽 `19.17`，`column 2` 宽 `29.17`（即使省略 `customWidth`，Excel 仍按 `width="30"` 生效，且两个 `<cols>` 块均被读取）。
- **原位重存**：Excel 将两个 `<cols>` 合并为一个 `<cols>` 块，并保留原有 `customWidth` 差异：
  ```xml
  <cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="2" width="30"/></cols>
  ```
