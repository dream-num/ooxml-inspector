# 扩展属性与自定义属性（`docProps/app.xml`、`docProps/custom.xml`）

`docProps/app.xml` 与 `docProps/custom.xml` 由包根关系 `/_rels/.rels` 定位，两者在 Transitional 与 Strict 下的关系类型与命名空间存在连字符与驼峰拼写差异。Excel for Mac 原生写出 `docProps/app.xml` 时仅输出已设置字段并本地化 `HeadingPairs` 组名，读取包含 5 种常见 `vt:*` 类型的合成 `docProps/custom.xml` 时可无弹窗识别并在重存后完整保留。

## 规范

依据 ECMA-376 Part 1 §15.2.12.3（Extended File Properties Part）、§15.2.12.2（Custom File Properties Part）、§22.2（`CT_Properties`）、§22.3（`CT_Properties` / `CT_Property`）与 §22.4（Variant Types `vt:*`）：

- **包级关系与命名空间**：
  - `docProps/app.xml` 通过包根 `_rels/.rels` 中关系类型 `extended-properties` 定位：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties`，根命名空间 `http://schemas.openxmlformats.org/officeDocument/2006/extended-properties`，变体类型命名空间 `http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes`；
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties`（使用驼峰而非连字符），根命名空间 `http://purl.oclc.org/ooxml/officeDocument/extendedProperties`，变体类型命名空间 `http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes`。
  - `docProps/custom.xml` 通过包根 `_rels/.rels` 中关系类型 `custom-properties` 定位：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties`，根命名空间 `http://schemas.openxmlformats.org/officeDocument/2006/custom-properties`；
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties`（使用驼峰而非连字符），根命名空间 `http://purl.oclc.org/ooxml/officeDocument/customProperties`。
- **`docProps/app.xml`（§22.2 `CT_Properties`）**：
  - 根元素 `<Properties>` 下为 `<xsd:all>`，包含 27 个可选标量/复合子元素，元素名在规范中为 PascalCase（如 `Application`、`AppVersion`、`Company`、`Manager`、`HeadingPairs`、`TitlesOfParts`、`DocSecurity`、`ScaleCrop`、`LinksUpToDate`、`SharedDoc`、`HyperlinksChanged`、`HLinks`、`DigSig`）。
  - `HeadingPairs` 与 `HLinks` 为 `CT_VectorVariant`（内嵌 `<vt:vector baseType="variant">`），`TitlesOfParts` 为 `CT_VectorLpstr`（内嵌 `<vt:vector baseType="lpstr">`），`DigSig` 为 `CT_DigSigBlob`（内嵌 `<vt:blob>`）。
- **`docProps/custom.xml`（§22.3 `CT_Property`）**：
  - `<Properties>` 下包含 0..n 个 `<property fmtid="..." pid="..." name="..." linkTarget="...">`。
  - `fmtid` 为必填 `ST_Guid`（用户自定义属性在 OLE/OOXML 中惯用 `{D5CDD505-2E9C-101B-9397-08002B2CF9AE}`）；`pid` 为必填 `xsd:int`，§22.3.2.2 要求从 `2` 开始且在同一 `fmtid` 内唯一。
  - 每个 `<property>` 包含恰好一个 `vt:*` 子元素（允许除 `<vt:variant>` 外的 33 种变体元素）。

核心属性 `docProps/core.xml` 见 [OPC Core Properties](../opc/core-properties.md)。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[文档属性样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/document-properties.xlsx)的 `docProps/app.xml`：

- 写出 `<Application>Microsoft Macintosh Excel</Application>`、`<DocSecurity>0</DocSecurity>`、`<ScaleCrop>false</ScaleCrop>`、`<HeadingPairs>`（`<vt:vector size="2" baseType="variant">` 包含本地化组名 `<vt:lpstr>工作表</vt:lpstr>` 与 `<vt:i4>1</vt:i4>`）、`<TitlesOfParts>`（`<vt:vector size="1" baseType="lpstr">` 包含工作表名）、`<Manager>`、`<Company>`、`<LinksUpToDate>false</LinksUpToDate>`、`<SharedDoc>false</SharedDoc>`、`<HyperlinksChanged>false</HyperlinksChanged>`、`<AppVersion>16.0300</AppVersion>`。
- 未设置的属性（如 `Template`、`HyperlinkBase`、`DigSig`、`Pages` 等 Word/PPT 专属统计字段）完全省略。

### 边界输入读取与重存

直接构造包含 `vt:lpwstr`（`Department="Engineering"`）、`vt:i4`（`BuildNumber=42`）、`vt:r8`（`Score=98.5`）、`vt:bool`（`Reviewed=true`）、`vt:filetime`（`ReviewDate=2026-06-15T12:00:00Z`）的合成 `.xlsx` 输入，交由 Excel 打开、通过 AppleScript 读回全部 5 项属性值并重新保存为[自定义属性重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/custom-properties.xlsx)：

- Excel 无修复提示，准确识别全部 5 项自定义属性（`ReviewDate` 在 UTC+8 本地时区读回 `2026年6月15日 星期一 20:00:00`）；
- 重存后完整保留全部 5 个 `<property>` 元素、`fmtid`、`pid="2".."6"` 与对应 `vt:*` 类型，并在 `_rels/.rels` 中写出标准 `custom-properties` 关系、`[Content_Types].xml` 中写出 `application/vnd.openxmlformats-officedocument.custom-properties+xml`。

## 未实测范围

以下分支仅核对 ECMA-376 Part 1 §22.2–§22.4 XSD，未在 Excel for Mac 中独立触发保存验证，且未覆盖 Windows Excel 与 Excel for the Web：

- Strict 命名空间（`http://purl.oclc.org/ooxml/officeDocument/extendedProperties`、`customProperties`、`docPropsVTypes`）的原生保存输出；
- `docProps/app.xml` 中主要面向 Word/PowerPoint 的统计字段（`Pages`、`Words`、`Characters`、`Lines`、`Paragraphs`、`Slides`、`Notes`、`HiddenSlides`、`MMClips`、`PresentationFormat`、`TotalTime`、`CharactersWithSpaces`）以及 `HLinks`、`DigSig`；
- `docProps/custom.xml` 中的 `linkTarget` 链接命名区域属性，以及罕见 Variant 类型（`i1`/`i2`/`i8`/`int`/`ui1`/`ui2`/`ui4`/`ui8`/`uint`/`r4`/`decimal`/`lpstr`/`bstr`/`date`/`cy`/`error`/`clsid`/`blob`/`oblob`/`stream`/`ostream`/`storage`/`ostorage`/`vstream`/`empty`/`null`/`vector`/`array`）。
