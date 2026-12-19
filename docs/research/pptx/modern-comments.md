# 现代批注与回复

PowerPoint 在幻灯片扩展中写入批注关系，正文和回复写在同一个批注 Part 中。删除作者列表中的作者后，重存文件仍有批注和回复。

## 规范

[MS-PPTX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/8337099d-6e28-412e-a45d-4c9710931d70) §2.1.5、§2.2.10、§2.16 和 §5.14 规定了批注的定位和载荷结构。

- 幻灯片根级扩展 `{6950BFC3-D8DA-4A85-94F7-54DA5524770B}` 包含 `commentRel`。必填属性 `r:id` 属于 Transitional 关系命名空间。显式内部关系类型为 `http://schemas.microsoft.com/office/2018/10/relationships/comments`，目标内容类型为 `application/vnd.ms-powerpoint.comments+xml`。扩展载荷与批注根 `cmLst` 的命名空间为 `http://schemas.microsoft.com/office/powerpoint/2018/8/main`。
- 列表含零到多个 [cm](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/161bc2c9-98fc-46b7-852b-ba7ee77e2e54)，依次为锚点选择组、可选位置 `pos`、可选回复列表 `replyLst`、可选正文 `txBody` 和可选 `extLst`。回复列表含零到多个 `reply`，回复仅有同样的可选正文与扩展。位置、正文及扩展分别引用 Transitional 的 `a:CT_Point2D`、`a:CT_TextBody` 和 `p:CT_ExtensionList`。
- 批注与回复要求 `id` 和 `authorId`（均派生自 [ST_Guid](sections.md#规范)），以及 `created`（[XML Schema 1.0 dateTime](https://www.w3.org/TR/xmlschema-2/#dateTime)）。`status` 为 token，可取 `active`（默认）、`resolved` 或 `closed`。作者另见[作者 Part](authors.md)。
- 仅批注有可选的起止日期时间 `startDate`、`dueDate`、作者标识列表 `assignedTo`、`title` 和 `complete`。后面三项默认分别为空列表、空串和 0%。[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §22.9.2.10 正文规定 0% 至 100%，Part 4 的 `shared-commonSimpleTypes.xsd` 要求带百分号，整数部分为一至两位数字或 100，小数部分可有一至两位。该模式允许 100 后带非零小数。

### 锚点

选择组允许单个 `pc:sldMkLst`、单个 `unknownAnchor`、零到多个 `ac:deMkLst` 或零到多个 `ac:txMkLst`。三类定位列表的 XSD 均为零到多个通配子元素，正文另以 ABNF 描述路径。

- MS-PPTX §2.12.3.11–21、§5.3 的 pc 命名空间为 `http://schemas.microsoft.com/office/powerpoint/2013/main/command`。页路径由 `docMk` 和 `sldMk` 组成，后者要求数字页标识 `sldId`，允许无符号 32 位创建标识 `cId`。母版和版式条目用各自的数字标识类型。
- [MS-ODRAWXML §2.29.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/7ac2b0dc-426e-4c42-a3f1-7be68542dbbe)、§5.27 的 ac 命名空间为 `http://schemas.microsoft.com/office/drawing/2013/main/command`。绘图条目要求无符号数字标识，允许创建 GUID。文本范围条目 `txMk` 要求有符号起点 `cp`，长度 `len` 可省略。可选上下文要求无符号 `hash` 并允许无符号 `len`。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

按[作者制样步骤](authors.md#原生写出)在第一页添加一条本地批注与一条回复。[替换身份字段后的副本](../../../packages/pptx/tests/fixtures/synthetic/comments/thread.pptx)保留第一页的 `rId2` 和对应的批注 Part。第二页无引用。第一条批注的页锚点为 `docMk`、`sldMk`，页标识 256，创建标识 1470278186。回复列表在正文之前，两段正文分别为 `Sample note 1` 与 `Reply 1`，均有独立创建时间。

### 边界输入读取与重存

分别原样重存[测试副本](../../../packages/pptx/tests/fixtures/synthetic/comments/thread.pptx)，以及按[作者实验](authors.md#边界输入读取与重存)删除缩写、重复作者、将作者 GUID 改为小写或清空作者列表后重存。五份输出仍含第一页批注关系、页标识 256、原批注及回复文本。清空作者列表后，批注中的作者引用仍保留。

## 未实测范围

未在 PowerPoint 中验证 Strict 宿主、其他平台、绘图与文本范围锚点、任务属性、超出 100% 的小数完成度、缺失锚点或异常关系。重做对照实验时 PowerPoint 打开超时，上述结果来自此前已保存的输入和重存文件。
