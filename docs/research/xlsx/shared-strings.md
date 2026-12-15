# SpreadsheetML 共享字符串与文本提取规范与 Excel 实测记录

本文档记录 `.xlsx` 共享字符串表（`sharedStrings.xml`）及富文本/注音/转义文本提取相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、`count`/`uniqueCount` 属性缺失或与 `<si>` 实际数量不一致时的 Excel 行为。

---

## 1. Part 定位与可选性

### 规范条款
- **ECMA-376 Part 1 §12.3.15（Shared String Table Part）**：共享字符串表通过 `workbook.xml.rels` 中 `sharedStrings` 关系定位，工作簿中最多包含 1 个共享字符串表；不包含共享字符串的工作簿可省略该 Part。
- **ECMA-376 Part 1 §18.4.9（`sst`）**：根元素为 `<sst>`，包含按 0-based 顺序排列的 `<si>`（String Item）子元素；单元格 `t="s"` 的 `<v>` 值即 `<si>` 的 0-based 下标。

### Excel 实测（Mac Excel `16.115.3`）
- **纯数值工作簿省略 `sharedStrings.xml`**：仅含 `<c r="A1"><v>99</v></c>` 的工作簿经 Excel 原位保存后，包内不生成 `xl/sharedStrings.xml`，也不存在 `sharedStrings` 关系。
- **重复字符串去重共享**：在 `A1`、`A2` 写入相同文本 `"Hello"` 后，Excel 写出 `count="5" uniqueCount="4"`，两格均引用 `<v>0</v>`。

---

## 2. `<si>` 文本结构、空白保留与 `<rPh>` 排除

### 规范条款
- **ECMA-376 Part 1 §18.4.8（`si`）**：单个字符串项可采用两种正文形态之一，并可附加东亚语言注音节点：
  1. 纯文本：单个直系 `<t>`（§18.4.12）；
  2. 富文本：多个 `<r>`（§18.4.4）运行段，每段包含可选 `<rPr>` 样式与 1 个 `<t>`；
  3. 附加注音：可选的 `<rPh>`（§18.4.6 Phonetic Run，内部也嵌套 `<t>`）与 `<phoneticPr>`。
- **空白保留**：含前导或尾随空白的 `<t>` 需携带 `xml:space="preserve"`。

### Excel 实测（Mac Excel `16.115.3`）
1. **Excel 原生写出**：
   ```xml
   <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="5" uniqueCount="4">
     <si><t>Hello</t></si>
     <si><t xml:space="preserve">  padded  </t></si>
     <si><t>line1
   line2</t></si>
     <si><r><t>Bold</t></r><r><rPr>...</rPr><t>Normal</t></r></si>
   </sst>
   ```
   观察到的事实：
   - 含前后空格的字符串写出 `xml:space="preserve"`；
   - 富文本中首段若沿用单元格基础字体样式，`<r>` 可省略 `<rPr>`。

2. **Excel 读取 `<rPh>` 与 `<r><t>` 拼接**：
   - 输入 `<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0"/></si>`：Excel 对象模型读出单元格值为 `"東京"`（长度 `2`），**不包含 `<rPh>` 内的 `"トウキョウ"`**。
   - 输入 `<si><r><t xml:space="preserve">Hello </t></r><r><t>World</t></r></si>`：Excel 读出 `"Hello World"`（长度 `11`），完整保留首段尾随空格。

---

## 3. `ST_Xstring`（`_xHHHH_`）转义语义

### 规范条款
- **ECMA-376 Part 1 §22.9.2.19（`ST_Xstring`）**：XML 1.0 不允许直接出现的控制字符（以及用于区分字面量下划线的 `_x005F_`）采用 `_xHHHH_` 十六进制转义序列编码（`H` 为 4 位十六进制数字）。

### Excel 实测（Mac Excel `16.115.3`）
- 输入 `<si><t>line1_x000D_&#10;line2</t></si>`：Excel 读出字符串长度为 `12`（`line1` + `\r` + `\n` + `line2`），说明 Excel 将 `_x000D_` 解码为 `U+000D`。
- 输入 `<si><t>literal_x005F_x000D_end</t></si>`：Excel 读出 `"literal_x000D_end"`，说明 Excel 将 `_x005F_` 解码为字面量 `_`，不触发二次解码。
