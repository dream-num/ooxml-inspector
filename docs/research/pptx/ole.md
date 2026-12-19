# OLE 对象与预览图

PowerPoint 在同一图形框的两个兼容分支中写出同一个嵌入工作簿。对象关系指向工作簿，预览图关系指向独立的图片。缺少其中一项能否打开，取决于声明所在的分支。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.3.2.2–4、§19.7.6、§20.1.10.42、§20.1.10.54、附录 A.3 与 Part 4 的 `pml.xsd` 规定了以下结构。

- `a:graphicData` 的通配符允许多个子元素（`dml-main.xsd` 的 `CT_GraphicalObjectData`）。`p:oleObj` 先声明 `p:embed` 或 `p:link` 二者之一，再声明预览图 `p:pic`。Strict 要求有图，Transitional 允许省略图并允许可选的 `spid`（token）。对象标识取图形框的非可视属性标识，预览图的标识不参与选择。
- `AG_Ole` 中 `r:id`、`name`、`showAsIcon`、`imgW` 和 `imgH` 均可省略。`CT_OleObject` 另有可选的 `progId`。名称默认空串，图标开关默认假，尺寸取值为 0 至 2147483647。
- 嵌入对象的 `followColorScheme` 可取 `none`（默认）、`full` 或 `textAndBackground`。链接对象的 `updateAutomatic` 默认假。两者都允许一个可选的 `p:extLst`（`CT_ExtensionList`）。
- Part 1 §15.2.10、§15.2.11 分别定义嵌入对象和嵌入包。幻灯片通过显式关系引用两者，关系类型末段分别为 `oleObject`、`package`，目标均可位于包内或包外。
- Part 3 的 `mc:AlternateContent` 通过 `Choice/@Requires` 指定所需的命名空间前缀，无匹配分支时可使用 `Fallback`。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[演示文稿母本](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)第一页选择“插入 → 对象 → 来自文件”，选择[工作簿](../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-deleted.xlsx)的副本并勾选“显示为图标”。保存后检查[嵌入工作簿样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/embedded-workbook.pptx)的 `ppt/slides/slide1.xml` 和对应关系表。

`a:graphicData/@uri` 为 `http://schemas.openxmlformats.org/presentationml/2006/ole`。`mc:Choice Requires="v"`（VML）和 `mc:Fallback` 各含一个 `p:oleObj`，名称为“工作表”，程序标识为 `Excel.Sheet.12`，尺寸为 965200 × 609600，均含空的 `p:embed`。两者均无 `spid`，共用 `rId2`（关系类型末段为 `package`，指向内嵌 xlsx）。仅回退分支有预览图，标识为 0，通过 `rId3` 引用 EMF 图片。

### 边界输入读取与重存

以[嵌入工作簿样张](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/embedded-workbook.pptx)为母本，仅修改第一页的 XML。“直接声明”指用回退中的整个对象替换兼容包装。逐个打开副本，无提示时保存并解包比较，提示修复时取消。

| 输入 | 观察结果 |
| --- | --- |
| 脱敏样张原样重存、直接声明、并列两份相同的直接声明 | 重存均为一组兼容分支，每个分支一个对象 |
| 直接声明将 `imgW` 设为 0，`followColorScheme` 设为 `full` | 两个分支均保留这两个值 |
| 将两分支分别扩展为完整图形框，包装移到形状树下 | 无提示，重存恢复为图形框内的兼容包装 |
| 仅删 Choice 中的 `r:id` | 打开无提示，重存补回 `rId2` |
| 仅删 Fallback 中的 `r:id` 或仅删其预览图 | 两例均提示修复 |
| 直接声明仅删 `r:id` 或仅删预览图 | 两例均提示修复 |
| 直接声明删去 `showAsIcon` | 无提示，重存为两个分支。若再单独删关系属性或预览图，两例均提示修复 |
| 直接声明删去预览图，加 `spid="_x0000_s1026"`，无配套 VML Part | 提示修复 |

对照上述原样、直接声明、并列两份、包装移到形状树下、仅删 Choice 关系属性五组输入与重存文件，逐项核对第一页对象关系与 `ppt/slides/_rels/slide1.xml.rels`。输入依次有 2、1、2、2、1 个显式对象引用，重存后各有两个，均经 `package` 关系指向同一份包内工作簿。

## 未实测范围

未在 PowerPoint 中验证外部目标、二进制 `oleObject` 关系、Strict、带配套 VML 的对象、链接对象及其他平台的行为。未激活嵌入对象。
