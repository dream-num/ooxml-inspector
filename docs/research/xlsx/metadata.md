# 单元格与值元数据（`xl/metadata.xml`）

单元格的 `cm` 和 `vm` 分别指向单元格元数据块和值元数据块。块中的 `rc.t` 从 1 开始编号，指定元数据类型。`rc.v` 从 0 开始编号，类型为 `XLMDX` 时指向 MDX 记录，其他类型则指向同名的未来元数据块。两种索引可同时出现在一格。

## 规范

- **ECMA-376 Part 1 §12.3.10（Sheet Metadata Part）**：
  - 通过 `workbook.xml.rels` 的 `sheetMetadata` 关系定位，工作簿最多包含 1 个 `sheetMetadata` Part。
  - 关系类型 URI：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/sheetMetadata`
- **ECMA-376 Part 1 §18.9.8（`metadata`）**：根元素 `<metadata>` 按严格顺序包含可选子区块：`<metadataTypes>` → `<metadataStrings>` → `<mdxMetadata>` → `<futureMetadata>`（`0..unbounded`）→ `<cellMetadata>` → `<valueMetadata>` → `<extLst>`。
- **ECMA-376 Part 1 §18.9.11、§18.9.10（`<metadataTypes>` / `<metadataType>`）**：容器至少含 1 条 `<metadataType>`；必填 `name`（`ST_Xstring`）与 `minSupportedVersion`（`xsd:unsignedInt`），其余 26 个行为标志均为可选 `xsd:boolean`（默认 `false`）。
- **ECMA-376 Part 1 §18.9.9、附录 A.2 的 `CT_MetadataStrings` 和 `CT_XStringElement`（`<metadataStrings>` / `<s>`）**：容器至少含 1 条 `<s v="..."/>`（`v` 为必填 `ST_Xstring` 属性）。
- **ECMA-376 Part 1 §18.9.4、§18.9.2（`<futureMetadata>` / `<bk>`）**：必填 `name`，可选 `count`，包含 `0..unbounded` 个 `<bk>`（内嵌可选 `<extLst>`）及容器级可选 `<extLst>`。
- **ECMA-376 Part 1 §18.9.3、§18.9.15、§18.9.17（`<cellMetadata>` / `<valueMetadata>`）**：容器至少含 1 个 `<bk>`，每个 `<bk>` 至少含 1 条 `<rc t="..." v="..."/>`（`t` 为 1-based 类型下标，`v` 为 0-based 元数据索引）。单元格 `<c cm="1"/>`（1-based）指向 `<cellMetadata>` 的第 1 个 `<bk>`。

### MDX 记录

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.9.5–7、§18.9.12–16、§18.18.44–46 及 Part 1、Part 4 的 `sml.xsd` 给出相同的 MDX 结构。可选的 `mdxMetadata` 至少有一条 `mdx`。每条记录必须指定连接名的零基字符串索引 `n` 和函数代码 `f`（`m`、`v`、`s`、`c`、`r`、`p`、`k`），并包含下表中的一个元素。函数的用途见 [Microsoft Support 多维数据集函数参考](https://support.microsoft.com/en-gb/excel/cube-functions-reference)。

| 元素 | 必填属性 | 其他声明 |
| --- | --- | --- |
| 元组 `t` | 无 | 可选区域标记 `ct`、索引 `si` 和格式号 `fi`，两种颜色 `bc`、`fc` 均为 4 字节十六进制。粗体、斜体、下划线和删除线默认假 |
| 集合 `ms` | 集合定义索引 `ns` | 排序 `o` 可取 `u`、`a`、`d`、`aa`、`ad`、`na`、`nd`，默认 `u` |
| 成员属性 `p` | `n`、`np` | 两个索引分别指定成员与属性名称 |
| 关键绩效指标 `k` | `n`、`np`、`p` | 前两者为字符串索引，属性代码可取 `v`、`g`、`s`、`t`、`w`、`m` |

元组和集合允许零个或多个 `n`，每项必填字符串索引 `x`，集合标志 `s` 默认假。索引、格式号和计数使用无符号整数，容器的 `count` 和元组、集合的 `c` 都可省略，默认 0。

MS-OI29500 [§2.1.726](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/81b51cf7-164b-4891-954e-cb4e39ee088d)、[§2.1.727](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/d374e3ff-60bd-40e1-baf5-58234957b0af) 和 [§2.1.731](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/6612d334-6b3a-4638-93d8-47b28879a01f) 把连接名索引、记录数及集合的索引和计数上限降为 2147483647。[§2.1.735](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/7497a2d0-2d18-4fe5-a580-79bc7ad04497) 还要求 `fi` 不超过 58，`ct` 须为可识别的语言标记且不能与 `si` 或 `fi` 并存。两版 XSD 都没有这些限制。

### 富值和动态数组扩展

[MS-XLSX §2.2.4.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3dd44d53-847b-402f-a8c7-41a85024caf7) 在 `futureMetadata/extLst` 列出 `XLRICHVALUE` 的 `rvb` 和 `XLDAPR` 的 `dynamicArrayProperties`。原生样张中两者都位于 `futureMetadata/bk/extLst`。两层容器在 Strict 和 Transitional 中均允许扩展列表。

[§2.4.76](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d54dccb6-2ecc-475d-97fe-4a9ae5d3f94e)、[§2.6.176](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/57149561-5faf-4660-95fb-140ba011990a) 和 [§5.21](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/9058338f-cf3b-4a7b-8f84-622e180eacc5) 将 `rvb` 定义在 `http://schemas.microsoft.com/office/spreadsheetml/2017/richdata`。其扩展 URI 为 `{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}`。唯一属性 `i` 必填，为富值的零基无符号整数索引。

[§2.6.208](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d1ef676d-d970-4ddd-b642-62f5e0c291e0) 和 [§5.25](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/878c8ac4-8548-4bfb-9ad4-b1378e0efed1) 允许 `dynamicArrayProperties` 内有一个可选的 `xda:extLst`，列表类型来自 SpreadsheetML。扩展 URI 为 `{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}`。XSD 将 `fDynamic` 和 `fCollapsed` 都声明为可选布尔值，正文另要求后者为 0 且应忽略。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[动态数组元数据样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/dynamic-array-metadata.xlsx)中写入动态数组公式 `=SEQUENCE(3,1)` 并保存：

- `xl/_rels/workbook.xml.rels` 自动生成 `Type=".../relationships/sheetMetadata" Target="metadata.xml"`。
- `xl/worksheets/sheet1.xml` 写出 `<c r="C1" cm="1"><f t="array" ref="C1:C3">_xlfn.SEQUENCE(3,1)</f><v>1</v></c>` 及溢出值 `C2=2`、`C3=3`。
- `xl/metadata.xml` 实际写出以下三个子区块：

```xml
<metadataTypes count="1">
  <metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>
</metadataTypes>
<futureMetadata name="XLDAPR" count="1">
  <bk>
    <extLst>
      <ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">
        <xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>
      </ext>
    </extLst>
  </bk>
</futureMetadata>
<cellMetadata count="1">
  <bk><rc t="1" v="0"/></bk>
</cellMetadata>
```

### 同一格中的两种元数据

解压[数组与模拟运算表原生样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/arrays-and-data-tables.xlsx)，核对 `Empty!H1` 的溢出错误（[构造过程](worksheet/formulas.md)）。该格同时带 `cm="1"` 和 `vm="1"`。两个区块首条记录分别为 `t="1" v="0"` 和 `t="2" v="0"`。类型表依次为 `XLDAPR`、`XLRICHVALUE`。后者在首个块的扩展中写出 `<xlrd:rvb i="0"/>`，扩展 URI 的字母为小写。

## 公开文件与第三方生成

- 解压微软公开的 [Retail Analysis Sample-no-PV.xlsx](https://github.com/microsoft/powerbi-desktop-samples/blob/main/powerbi-service-samples/Retail%20Analysis%20Sample-no-PV.xlsx)，核对 `xl/metadata.xml`。唯一类型为 `XLMDX`，值记录为 `t="1" v="0"`。唯一的 `<mdx n="0" f="s"><ms ns="1" c="0"/></mdx>` 引用字符串表的第一个连接名和第二个集合表达式。集合明确写出零计数，无成员子项。未连接数据源。
- 用 XlsxWriter 3.2.9 的 `embed_image` 在 A1、B2 两次嵌入同一张 PNG。两格均写出 `vm="1"`，只有一个值元数据块，`rvb` 也位于块内且 `i="0"`。

## 未实测范围

本机 Excel 有其他工作簿的模态窗口。未实测容器级扩展、动态数组的内层扩展和 fCollapsed 非零值、MDX 元组、成员属性及关键绩效指标的原生写出，未验证 Office 附加限制、第三方图片重存和 Stocks、Geography 文件。Windows Excel、Excel 网页版及 Strict 写出均未实测。
