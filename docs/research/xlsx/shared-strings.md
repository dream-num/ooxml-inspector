# 共享字符串表与文本提取（`xl/sharedStrings.xml`）

共享字符串表（`xl/sharedStrings.xml`）为可选 Part，单元格 `t="s"` 的 `<v>` 为 `<si>` 的 0-based 下标。Excel 按每个 `<t>` 生效的 `xml:space` 处理首尾空白，再拼接直系 `<t>` 或所有 `<r>/<t>`，排除东亚注音 `<rPh>` 内的 `<t>`，并对 `ST_Xstring` 的 `_xHHHH_` 执行单趟解码（`_x005F_` 还原为字面量 `_`，不触发二次解码）。

## 规范

- **Part 定位与可选性（ECMA-376 Part 1 §12.3.15、§18.4.9）**：
  - 通过 `workbook.xml.rels` 的 `sharedStrings` 关系定位；工作簿最多包含 1 个共享字符串表，不包含共享字符串时可省略该 Part。
  - 根元素 `<sst>` 按 0-based 顺序包含 `<si>`（String Item）子元素；单元格 `t="s"` 的 `<v>` 值即 `<si>` 的 0-based 下标。
- **`<si>` 文本结构与空白保留（ECMA-376 Part 1 §18.4.8、§18.4.12）**：
  - 单个字符串项可采用纯文本（单个直系 `<t>`）或富文本（多个 `<r>` 运行段，每段含可选 `<rPr>` 样式与 1 个 `<t>`），并可附加东亚语言注音 `<rPh>`（内部也嵌套 `<t>`）与 `<phoneticPr>`。
  - [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.4.12 的 `<t>` 使用 `ST_Xstring`。Schema 中 `CT_Rst` 和 `CT_RElt` 的文本类型本身不定义拼接时的裁剪算法。
  - [XML 1.0 §2.10](https://www.w3.org/TR/xml/#sec-white-space) 规定 `xml:space="preserve"` 表示保留空白，`default` 恢复应用的默认处理。声明对后代生效，直至被更近的声明覆盖。没有声明的根元素不指定处理方式。XML 不规定应用默认如何裁剪。[§2.3](https://www.w3.org/TR/xml/#sec-common-syn) 的空白字符为 U+0020、U+0009、U+000D、U+000A。
  - `CT_Rst` 同时用于 `sharedStrings.xml` 的 `<si>`、工作表 `<c t="inlineStr">` 的 `<is>` 以及 `comments*.xml` 的 `<comment>/<text>`。
- **富文本运行段 `<r>` / `<rPr>`（ECMA-376 Part 1 §18.4.4、§18.4.7）**：
  - `<r>`（`CT_RElt`）按序包含可选 `<rPr>`（`0..1`）与必填 `<t>`（`1..1`，`ST_Xstring`）。
  - `<rPr>`（`CT_RPrElt`）为无序 `<choice maxOccurs="unbounded">`，支持 15 个与 `<font>`（§18.8.22）同构的字体样式子元素，唯一标签名差异为字体名使用 `<rFont>`（而非 `<name>`）：`rFont`、`charset`、`family`、`b`、`i`、`strike`、`outline`、`shadow`、`condense`、`extend`、`color`、`sz`、`u`、`vertAlign`、`scheme`。
- **东亚注音 `<rPh>` / `<phoneticPr>`（ECMA-376 Part 1 §18.4.6、§18.4.3）**：
  - `<rPh>`（`CT_PhoneticRun`）携带必填 `sb`、`eb`（`xsd:unsignedInt`）与必填 `<t>`。
  - `<phoneticPr>`（`CT_PhoneticPr`）携带必填 `fontId`（`ST_FontId`），以及可选 `type`（`ST_PhoneticType`，默认 `fullwidthKatakana`）与 `alignment`（`ST_PhoneticAlignment`，默认 `left`）。
- **`ST_Xstring`（`_xHHHH_`）转义（ECMA-376 Part 1 §22.9.2.19）**：
  - XML 1.0 不允许直接出现的控制字符（以及用于区分字面量下划线的 `_x005F_`）采用 `_xHHHH_` 十六进制转义序列编码（`H` 为 4 位十六进制数字）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

- **纯数值工作簿省略 `sharedStrings.xml`**：仅含 `<c r="A1"><v>99</v></c>` 的工作簿经 Excel 原位保存后，包内不生成 `xl/sharedStrings.xml`，也不存在 `sharedStrings` 关系。
- **共享去重、空白保留与富文本**：在[共享字符串样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/shared-strings.xlsx)中向 `A1`、`A2` 写入相同文本 `"Hello"`，并写入含前后空白、换行及部分加粗的文本后，Excel 写出 `count="5" uniqueCount="4"`，`A1` 与 `A2` 均引用 `<v>0</v>`：

```xml
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="5" uniqueCount="4">
  <si><t>Hello</t></si>
  <si><t xml:space="preserve">  padded  </t></si>
  <si><t>line1
line2</t></si>
  <si><r><t>Bold</t></r><r><rPr>...</rPr><t>Normal</t></r></si>
</sst>
```

- 含前后空格的字符串写出 `xml:space="preserve"`。
- 富文本首段沿用单元格基础字体样式时，`<r>` 可省略 `<rPr>`。

### 边界输入读取与重存

- **`<rPh>` 排除与 `<r><t>` 拼接**：
  - 输入 `<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0"/></si>`：Excel 对象模型读出单元格值为 `"東京"`（长度 `2`），不包含 `<rPh>` 内的 `"トウキョウ"`。
  - 输入 `<si><r><t xml:space="preserve">Hello </t></r><r><t>World</t></r></si>`：Excel 读出 `"Hello World"`（长度 `11`），完整保留首段尾随空格。
- **`ST_Xstring`（`_xHHHH_`）转义解码**：
  - 输入 `<si><t>line1_x000D_&#10;line2</t></si>`：Excel 读出字符串长度为 `12`（`line1` + `\r` + `\n` + `line2`），将 `_x000D_` 解码为 `U+000D`。
  - 输入 `<si><t>literal_x005F_x000D_end</t></si>`：Excel 读出 `"literal_x000D_end"`，将 `_x005F_` 解码为字面量 `_`，不触发二次解码。
- **富文本 `<rPr>`、注音与内联字符串 `<is>` 往返重存**（重存结果见[富文本重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/rich-text.xlsx)）：
  - **多段 `<rPr>`**：向工作簿注入含 `<b/>`、`<i/>`、`<strike/>`、`<u val="double"/>`、`<u/>`、`<outline/>`、`<shadow/>`、`<extend val="1"/>`、`<condense val="0"/>`、`<vertAlign val="superscript"/>`、`<vertAlign val="subscript"/>`、`<sz>`、`<color rgb>`、`<color theme tint>`、`<rFont>`、`<family>`、`<charset>`、`<scheme>` 的三段富文本，Excel 无弹窗打开并读出纯文本 `"Styled 2sub"`；原位重存后保留所有非默认样式属性并省略 `<condense val="0"/>`。
  - **注音往返**：`<si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0" type="fullwidthKatakana" alignment="center"/></si>` 原位重存后保留 `<rPh>` 与 `<phoneticPr fontId="0" alignment="center"/>`（省略默认值 `type="fullwidthKatakana"`），单元格读数仍为 `"東京"`。
  - **内联富文本 `<is>`**：输入 `<c r="A3" t="inlineStr"><is><r><rPr><b/><color rgb="FF0000FF"/></rPr><t>Inline</t></r><r><t>Run</t></r></is></c>`，Excel 读出 `"InlineRun"` 并保留局部样式，重存时将其归一化迁移至 `xl/sharedStrings.xml`。

## Excel for Mac 16.118.1（1219）实测

### 边界输入读取与重存

分别把以下合成输入放入 `sharedStrings.xml`，由 `t="s"` 单元格引用。打开并重存后，对照相应 `<si>` 的正文。无样式的相邻运行段在重存时合并，首尾空白在合并前已逐段处理。

| 输入 | 重存后的正文 |
| --- | --- |
| `<si><t>  plain  </t></si>` | `<t>plain</t>` |
| `<si><t xml:space="preserve">  preserved  </t></si>` | `<t xml:space="preserve">  preserved  </t>` |
| `<si><r><t>  r1  </t></r><r><t>  r2  </t></r></si>` | `<t>r1r2</t>` |
| `<si><r><t xml:space="preserve">  r1  </t></r><r><t>  r2  </t></r></si>` | `<t xml:space="preserve">  r1  r2</t>` |

另以根元素声明保留空白，第二项局部恢复默认处理：

```xml
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xml:space="preserve">
  <si><t>  inherited  </t></si>
  <si><t xml:space="default">  explicit_default  </t></si>
</sst>
```

往返后两项分别为 `"  inherited  "` 和 `"explicit_default"`。首项继承根元素的声明，第二项去除两端空格。内联字符串和字符串缓存见[单元格实测](./worksheet/cells.md)。

## 未实测范围

上述空白实验未单独覆盖传统批注、其他祖先层级或 Strict 输入。

Windows Excel、Excel for the Web、Strict 写出，以及 `count`/`uniqueCount` 属性缺失或与 `<si>` 实际数量不一致时的 Excel 行为均未实测。
