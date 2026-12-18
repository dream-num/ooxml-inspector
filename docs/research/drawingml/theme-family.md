# 主题家族与变体（`thm15:themeFamily`）

Mac Excel 样张中的主题家族名称可以与主题根元素的名称不同。给 Facet 主题单独更换字体或配色后，家族名称、主题 ID 和变体 ID 均保持不变。Excel 使用的扩展 URI 与规范所列的 URI 不同。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.6.9、§20.1.2.2.14–15 及 Part 1、Part 4 的 `dml-main.xsd` 规定，[主题](./theme.md)根元素可在末尾包含一个 `a:extLst`。其中可有零到多个 `a:ext`，每项必须声明 `uri`（`xsd:token`）。通用类型 `CT_OfficeArtExtension` 允许零到多个子元素。Strict 和 Transitional 的约束相同，`a:` 分别表示 `http://purl.oclc.org/ooxml/drawingml/main` 和 `http://schemas.openxmlformats.org/drawingml/2006/main`。

[MS-ODRAWXML §2.2.8](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/8a43ddab-f812-47f1-aed7-ea0db3fa5d44) 将 `http://schemas.microsoft.com/office/thememl/2012/main` 列为 `themeFamily` 的扩展 URI。该地址也是 [§2.4.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/bfee84d2-e635-43b8-841d-5399db246a6d) 定义的元素命名空间，下文记为 `thm15:`。

[§2.4.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/787e248c-5bbf-41be-8107-33c1147d9669) 和 [§5.17](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/de6e746a-c9e3-48ad-884a-774aac2ad80d) 定义了 `CT_ThemeFamily`。

- `name`（`xsd:string`）、`id` 和 `vid` 均必填，依次表示已应用的主题名称、主题 GUID 和变体 GUID。条款未要求 `name` 与 `a:theme/@name` 相同。
- 两个 GUID 采用 `ST_Guid`。按 ECMA-376 Part 1 §22.9.2.4 和两套 `shared-commonSimpleTypes.xsd`，该类型基于 `xsd:token`，值带花括号，五段大写十六进制数字的长度依次为 8、4、4、4、12。
- 唯一可选子元素是 `thm15:extLst`，至多一次。其类型为 `a:CT_OfficeArtExtensionList`，条目为 `a:ext`。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

通过 AppleScript 在[工作簿副本](../../../packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx)上直接保存或应用 Excel 自带主题，再从 Facet 副本分别更换整套主题、配色或字体。解包检查 `xl/theme/theme1.xml`。七组输出的 `a:theme/a:extLst` 均有一个 `a:ext`，其中仅含一个 `thm15:themeFamily`。与 §2.2.8 不同，`a:ext/@uri` 均为 `{05A4C25C-085E-4340-85A3-A5531E510DB2}`，元素命名空间与规范一致。

| 操作 | 主题根名称 | 家族名称 | 主题与变体 ID |
| --- | --- | --- | --- |
| 直接保存 | Office 主题（末尾有两个 U+200B） | Office Theme | 作为 Office 对照 |
| 应用 Facet | Facet | Facet | 两者均与 Office 不同 |
| 应用 Office 2013 - 2022 Theme | Office 2013 - 2022 Theme | Office 2013 - 2022 Theme | 两者均与 Office 不同 |
| 应用 Wood Type | Wood Type | Wood Type | 两者均与 Office 不同 |
| 从 Facet 改用 Office Theme | Office Theme | Office Theme | 两者均与 Office 对照一致 |
| 从 Facet 单独加载 Blue 配色 | Facet | Facet | 两者均与 Facet 一致 |
| 从 Facet [单独加载 Arial 字体方案](../../../packages/xlsx/tests/fixtures/excel-native/workbook/theme-facet-arial.xlsx) | Facet | Facet | 两者均与 Facet 一致 |

换配色后，`a:clrScheme/@name` 为“蓝色”（末尾有两个 U+200B），字体方案仍为 Facet。换字体后，`a:fontScheme/@name` 为 Arial，配色仍为 Facet。两份文件均保留 Facet 的 `id="{C0C680CD-088A-49FC-A102-D699147F32B2}"` 与 `vid="{CFBC31BA-B70F-4F30-BCAA-4F3011E16C4D}"`。

### 边界输入读取与重存

内置 `Wood Type.thmx` 的 `theme/theme/theme1.xml` 中，两个 GUID 都含小写字母。应用该主题后，工作簿中的两个 GUID 对应字母均为大写。此操作验证了从模板应用主题时的写出，未验证直接打开带小写 GUID 的 XLSX。

七份文件脱敏后分别用 Excel 重新打开并保存，每份的主题 XML 与重存前逐字节一致。另用 openpyxl 3.1.3 读取并另存 Arial 样张，主题 XML 同样逐字节一致。

## 未实测范围

Windows 版 Excel、Excel 网页版、Strict 原生写出、采用 §2.2.8 所列 URI 或带嵌套扩展的文件在 Excel 中的读取与重存均未实测。
