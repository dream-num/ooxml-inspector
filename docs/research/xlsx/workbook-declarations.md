# 工作簿的符合性、函数分组、嵌入范围和恢复声明

工作簿作为对象嵌入演示文稿后，样张多出一条 `oleSize`，指明显示区域。另有两项恢复属性的默认值在规范正文与 XSD 中相反，只有属性显式出现时才能直接读到文件声明的值。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.2.27 和 Strict、Transitional 的 `sml.xsd`、`shared-commonSimpleTypes.xsd` 对下列声明使用相同的结构与类型。

| 声明 | 位置与基数 | 取值 |
| --- | --- | --- |
| `workbook/@conformance`（§22.9.2.2） | 可选 | `strict` 或 `transitional`。§18.2.27 指定省略时默认为后者，XSD 未指定默认值 |
| `functionGroups`（§18.2.14–15） | 位于 `sheets` 之后、`externalReferences` 之前，最多一次 | `builtInGroupCount` 为可选的无符号整数，默认 16，表示内建组数。`functionGroup` 可出现零到多次，其 `name` 在 XSD 中为可选的 `ST_Xstring` |
| `oleSize`（§18.2.16、§18.18.62） | 位于 `calcPr` 之后、`customWorkbookViews` 之前，最多一次 | 必填的 `ref` 类型为 `ST_Ref`，基础类型为字符串 |
| `fileRecoveryPr`（§18.2.11） | 位于 `webPublishing` 之后、`webPublishObjects` 之前，零到多次 | 四个属性均为可选布尔值，分别描述自动恢复、崩溃保存、数据恢复和修复加载 |

**正文与 XSD 分歧**。§18.2.11 指定 `autoRecover` 默认为假、`dataExtractLoad` 默认为真。两版 `CT_FileRecoveryPr` 分别指定真、假。两者对 `crashSave` 与 `repairLoad` 的默认值均为假。[MS-OI29500 §2.1.572](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/edcec9df-5b19-418e-b917-08b7fd2c4bda) 描述崩溃后的标记变化，未裁定省略时的默认值。

**Office 补充说明**。[§2.1.575](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/729549d8-8893-4b56-b659-7bd3dbada57e) 和 [§2.1.576](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/6b54db2c-bdb0-48d7-9ff7-2aeda743c8d2) 要求提供分组名称，转义前最多 32 个字符，内建组数、显式组数及二者之和均不得超过 255。XSD 未加这些限制。[§2.1.577](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/170f8575-e90e-4b76-b952-09242531771f) 将 `oleSize/@ref` 解释为嵌入对象的显示区域。[§2.1.1090](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/fe7f7a7d-5ec7-41f8-8631-3ac7884f0883) 描述了单个单元格或以冒号分隔的左上角和右下角引用。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

复核[插入对象实验](../pptx/ole.md#原生写出)的两份文件。[原始工作簿](../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-deleted.xlsx)的 `xl/workbook.xml` 没有 `oleSize`。[演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/embedded-workbook.pptx)以图标方式嵌入的 `ppt/embeddings/Microsoft_Excel____.xlsx` 在同一位置声明 `<oleSize ref="A1:D1"/>`。该范围以单元格表示，与幻灯片上对象的尺寸分开记录。

## 公开文件核对

在 Apache POI 公开样张（版本 `e34e5aa20f91862c692afa6f5da86c5f1f32083f`） 的 `SimpleStrict.xlsx`、`SampleSS.strict.xlsx` 和 `sample.strict.xlsx` 中，`xl/workbook.xml` 均使用 Strict 主命名空间并显式写入 `conformance="strict"`。这三份文件中均未见函数分组和恢复声明。

## 未实测范围

本次仅静态核对已有文件。桌面 Excel 有其他工作簿的模态窗口，未实测函数分组的名称与数量边界、恢复属性的默认值、多条声明、非标准引用或符合性声明与命名空间不一致时的打开和重存行为。未实测其他平台或 Strict 原生写出。
