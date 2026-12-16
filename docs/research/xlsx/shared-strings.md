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

---

## 4. 富文本运行段 `<r>` / `<rPr>` 与东亚注音 `<rPh>` / `<phoneticPr>`

### 规范条款
- **ECMA-376 Part 1 §18.4.4（`CT_RElt`）**：`<r>` 按序包含可选 `<rPr>`（0..1）与必填 `<t>`（1..1，`ST_Xstring`）。
- **ECMA-376 Part 1 §18.4.7（`CT_RPrElt`）**：`<rPr>` 为无序 `<choice maxOccurs="unbounded">`，支持 15 个与 `<font>`（§18.8.22）同构的字体样式子元素，唯一标签名差异为字体名使用 `<rFont>`（而非 `<name>`）：`rFont`、`charset`、`family`、`b`、`i`、`strike`、`outline`、`shadow`、`condense`、`extend`、`color`、`sz`、`u`、`vertAlign`、`scheme`。
- **ECMA-376 Part 1 §18.4.6（`CT_PhoneticRun`）与 §18.4.3（`CT_PhoneticPr`）**：`<rPh>` 携带必填 `sb`/`eb`（`xsd:unsignedInt`）与必填 `<t>`；`<phoneticPr>` 携带必填 `fontId`（`ST_FontId`）及可选 `type`（`ST_PhoneticType`，默认 `fullwidthKatakana`）与 `alignment`（`ST_PhoneticAlignment`，默认 `left`）。
- **适用范围**：`CT_Rst` 同时用于 `sharedStrings.xml` 的 `<si>`、工作表 `<c t="inlineStr">` 的 `<is>` 以及 `comments*.xml` 的 `<comment>/<text>`。

### Excel 实测（Mac Excel `16.115.3`）
- **多段 `<rPr>` 往返保存**：向工作簿注入含 `<b/>`、`<i/>`、`<strike/>`、`<u val="double"/>`、`<u/>`、`<outline/>`、`<shadow/>`、`<extend val="1"/>`、`<condense val="0"/>`、`<vertAlign val="superscript"/>`、`<vertAlign val="subscript"/>`、`<sz>`、`<color rgb>`、`<color theme tint>`、`<rFont>`、`<family>`、`<charset>`、`<scheme>` 的三段富文本，Excel 无弹窗打开并读出纯文本 `"Styled 2sub"`；原位重存后保留所有非默认样式属性并省略 `<condense val="0"/>`。
- **注音往返保存**：`<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0" type="fullwidthKatakana" alignment="center"/></si>` 原位重存后保留 `<rPh>` 与 `<phoneticPr fontId="0" alignment="center"/>`（省略默认值 `type="fullwidthKatakana"`），单元格读数仍为 `"東京"`。
- **内联富文本 `<is>`**：输入 `<c r="A3" t="inlineStr"><is><r><rPr><b/><color rgb="FF0000FF"/></rPr><t>Inline</t></r><r><t>Run</t></r></is></c>`，Excel 正常读出 `"InlineRun"` 并保留局部样式，重存时将其归一化迁移至 `xl/sharedStrings.xml`。
