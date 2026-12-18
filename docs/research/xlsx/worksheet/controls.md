# 工作表控件的引用与锚点

Excel for Mac 在控件列表和每条控件声明外各写一层兼容性分支。控件位置写在工作表中，复选框状态与链接单元格写在单独的属性文件中。锚点的 `from` 和 `to` 使用工作表命名空间，与 Schema 不同。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.1、§18.3.1.19–21 与 Part 1、Part 4 的 `sml.xsd` 定义了以下结构。两套 Schema 中这四个类型的定义一致。

| 元素 | 约束 |
| --- | --- |
| `controls` | 工作表中至多一组，组内至少一个 `control` |
| `control` | 必填 `shapeId` 为无符号整数，`r:id` 为关系 ID。可选的 `name` 为 `xsd:string`。至多一个 `controlPr` |
| `controlPr` | 必须有一个 `anchor`。可选的 `r:id` 与外层控件的关系分别声明。`macro`、`linkedCell` 和 `listFillRange` 为 `ST_Formula`，派生自 `ST_Xstring`。`altText` 和 `cf` 也用 `ST_Xstring`，`cf` 默认 `pict` |
| `anchor` | 依次要求 `xdr:from` 和 `xdr:to`。`moveWithCells` 和 `sizeWithCells` 默认假。正文另列无符号整数 `z-order`，两套 Schema 均未声明它 |

`controlPr` 的 `locked`、`defaultSize`、`print`、`autoFill`、`autoLine` 和 `autoPict` 默认真，`disabled`、`recalcAlways` 和 `uiObject` 默认假。Part 1 §20.5.2.15、§20.5.2.32 及 `dml-spreadsheetDrawing.xsd` 规定端点依次含 `col`、`colOff`、`row`、`rowOff`。行列是从零开始的非负 `xsd:int`，偏移用 `ST_Coordinate`。

Part 3 §10.2.1–3 要求 `mc:AlternateContent` 含至少一个 `mc:Choice`，末尾可有一个 `mc:Fallback`。`Requires` 是无前缀的属性，列出选择该分支所需的命名空间前缀。每个前缀按当前 `Choice` 处生效的命名空间声明解析。控件或列表应放在分支内，不能直接放在 `AlternateContent` 下。

[MS-OI29500，2026-08-18 版](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-OI29500/%5bMS-OI29500%5d-260818.docx) §2.1.603–605 将 `shapeId` 限定为 1 至 67098623，控件名要求唯一且不超过 32 个字符，控件数上限为 65535。§2.1.588 指出 Excel 忽略 `z-order`，Office 不实现只随单元格调整大小而不移动的组合。

[MS-XLSX §2.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d054a6d-4f94-4082-837a-f939fd8d4a45) 规定表单控件可通过 `ctrlProp` 关系引用以 `x14:formControlPr` 为根的属性文件。[MS-OI29500 §2.1.604](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ee6983cc-1d54-4770-b179-a332e5bb8ffa) 列出 Excel 在表单控件上忽略的工作表属性，包括 `linkedCell` 和 `listFillRange`。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 在[使用范围样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/used-range.xlsx)副本的 Empty 工作表添加三个复选框。将第二个设为自由浮动并解锁，在 F1:F3 写入 Sun、Rain、Wind，再添加下拉框与数值调节按钮。保存为[五控件样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/form-controls.xlsx)。

| 名称 | shapeId / 关系 | 对象模型读数 | 工作表锚点的移动和缩放开关 |
| --- | --- | --- | --- |
| Flag | 1025 / rId3 | 选中，链接 `$A$2`，不打印 | 1、省略 |
| Second | 1026 / rId4 | 混合状态，未锁定 | 均省略 |
| Third | 1027 / rId5 | 未选中 | 1、省略 |
| Choose | 1028 / rId6 | 列表源 `$F$1:$F$3`，索引 2，链接 `$B$3` | 1、省略 |
| Steps | 1029 / rId7 | 值 15，范围 3 至 70，步长 2，链接 `$B$4` | 1、1 |

两层 `mc:Choice` 均写出 `Requires="x14"`，都没有回退分支。两处 `x14` 都引用工作表根元素声明的 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main`。`from` 和 `to` 位于 SpreadsheetML 主命名空间，内部四个坐标元素均使用绘图命名空间。Flag 的起点列、行分别为 1、2，偏移为 88900、0。工作表 `controlPr` 未写出 `linkedCell` 或 `listFillRange`，对应地址可在属性文件的 `fmlaLink`、`fmlaRange` 中找到。

脱敏后重开，A2 为真，B3 和 B4 分别为 2 和 15。重存前后的 `controls` 子树、工作表关系文件和五份属性文件逐字节相同。

### 边界输入读取与重存

在只有三个复选框的副本上，分别修改第二个复选框的名称。32 个 ASCII 字符原样写出，33 个字符赋值报错并保留 Second。赋值 Flag 后写出 Check Box 2，赋值 flag 后可与 Flag 同时保存。`Check_x0041_` 按字面写出。

在五控件副本中，仅把全部 `from`、`to` 改为 Schema 指定的 `xdr:from`、`xdr:to`。Excel 打开时提示部分内容有问题，拒绝恢复，未取得重存件。

在五控件样张的独立副本中，分别更改首个控件的 XML 声明。以下成功重存的输入均未出现恢复提示。

| 改动 | 工作表重存结果 |
| --- | --- |
| 仅将工作表 `control/@name` 改为 32 或 33 个 A，或改成第二个控件名 `Second` | 均恢复为 `Flag` |
| 同时修改工作表中的 `control/@name`、`drawing1.xml` 的 `xdr:cNvPr/@name` 和 `vmlDrawing1.vml` 的 `v:shape/@id` | 32 和 33 个 A 均保留。改为 `Second` 后两个控件均保留该名称 |
| 仅将工作表 `shapeId` 改为 67098623 或 67098624 | 均重写为 2 |

名称长度和重名的文件读取结果与对象模型赋值不同。形状编号与关联绘图不一致时，重写结果不能证明 Excel 可写出超界编号。仅将工作表 `shapeId` 改为 0 时，自动化连接中断（`-609`），未取得重存件，无法确定原因。

## openpyxl 3.1.3 重存

用 `load_workbook` 打开五控件样张，直接另存后工作表未保留 `controls`，包中也没有 `xl/ctrlProps/` 文件。未用 Excel 打开该输出。

## 未实测范围

未实测 Windows、网页版、原生 Strict、ActiveX、未绑定前缀、分支外的控件、无兼容性分支的直接声明、回退分支、非 ASCII 名称长度边界、同步修改关联绘图编号及 65535 项数量边界。自动化连接中断后未继续用超大列表或极端编号探测。
