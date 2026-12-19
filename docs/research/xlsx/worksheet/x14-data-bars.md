# 条件格式数据条的两处声明

标准规则和工作表扩展可以分别声明同一条数据条的属性。Excel for Mac 原生样张用 GUID 关联两处声明。两处仅大小写不同时，Excel 重存保留关联并统一写成大写。仅改动扩展 GUID 后，重存文件保留标准规则，移除了失配的扩展。六组颜色节点不符合正文出现条件的合成输入均无修复提示打开，重存时 Excel 补写、改写或删除了颜色节点。

## 规范

[MS-XLSX §2.2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627) 定义了两处扩展。表中的 x14 对应 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main`，xm 对应 `http://schemas.microsoft.com/office/excel/2006/main`。

| 位置 | ext URI | 载荷 |
| --- | --- | --- |
| 标准 `conditionalFormatting/cfRule/extLst` | `{B025F937-C7B1-47D3-B67F-A62EFF666E3E}` | `x14:id` 的 GUID 文本 |
| 工作表根级 `extLst` | `{78C0D931-6437-407D-A8EE-F0AAD7539E65}` | `x14:conditionalFormattings` |

[§2.6.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/ecd8b657-48f7-410b-b856-c4ad9c2fe127) 和 [§2.6.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/98f4ba7a-b8f8-4969-92a0-d671d5d8ca8a) 要求容器至少含一个区域块。[§5.4 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0a377581-c743-4ace-bfcd-22f359e70165) 允许块内有零到多条规则，随后是可选的 `xm:sqref` 与 `extLst`。区域块的 `pivot` 默认值为假。

[§5.4 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0a377581-c743-4ace-bfcd-22f359e70165) 将 `x14:id` 和 `x14:cfRule` 的可选属性 `id` 均声明为 `ST_Guid`。按 [ECMA-376 Part 1 §22.9.2.4](../revision-uids.md#规范)，花括号内五段长度为 8、4、4、4、12，以连字符分隔，十六进制字符限于 `[0-9A-F]`。

根据 [§2.6.27 CT_CfRule](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/025ea6e4-ad42-43ea-a016-16f4e4688ac8)，有正整数 `priority` 的扩展规则独立生效。没有 `priority` 时，扩展通过自身 `id` 匹配标准规则的 `x14:id`，补充数据条信息。缺少 `id` 或找不到匹配项时应用应忽略该补充信息。

[§2.6.30 CT_DataBar](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/88c5ca0a-3a34-4fad-8c91-fdb4550d3fe1) 要求先写两个阈值，再按正填充、边框、负填充、负边框、轴线顺序写适用的颜色。长度百分比上下界为 0 与 100，省略时最短、最长分别为 10、90。默认显示数值、渐变填充、无边框，方向取上下文，轴位置自动。负填充默认独立，负边框默认跟随正边框。

正文规定下列颜色节点在对应条件成立时必须出现，否则必须省略。XSD 在同一序列中将五个节点均声明为 `minOccurs="0" maxOccurs="1"`，未表达这些条件。

| 颜色节点 | 出现条件 |
| --- | --- |
| `fillColor` | 父规则声明 `priority` |
| `borderColor` | `border` 为真 |
| `negativeFillColor` | `negativeBarColorSameAsPositive` 为假 |
| `negativeBorderColor` | 有边框且 `negativeBarBorderColorSameAsPositive` 为假 |
| `axisColor` | `axisPosition` 不是 `none` |

[§2.6.26 CT_Cfvo](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/15094f93-f587-4f4e-be74-1fbdc93da768) 的阈值可使用 `xm:f`。[阈值类型](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/df3812c6-077a-4ecd-853f-95e9c593ed38) 中 `autoMin` 与 `autoMax` 专用于数据条。四种极值类型不携带公式，数据条阈值不写 `gte`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-data-bars.xlsx) 的 Bars 表两列分别填入 -10、0、15、30 和 -4、0、4、9。用 AppleScript 在两个区域分别创建 `databar format condition`，第一列保持初始设置，第二列改为实心、有边框、中轴线且隐藏数值。保存后检查 sheet1.xml。

| 区域 | 标准规则 | 工作表扩展 | 重新打开后的对象读数 |
| --- | --- | --- | --- |
| A1:A4 | 优先级 1，颜色 `FF638EC6` | `axisPosition="none"`，省略 `gradient` | 渐变、无轴、显示数值 |
| B1:B4 | 优先级 2，同色，`showValue="0"` | `gradient="0"`、`border="1"`、`axisPosition="middle"`，边框与轴均为黑色 | 实心、中轴、隐藏数值 |

两条扩展都没有 `priority`，分别与标准规则的 GUID 相等。最短和最长为 0、100。对脱敏样张仅执行打开和重存，标准与扩展的元素、属性和文本均保持一致。

### 边界输入读取与重存

- **阈值与方向**。将 A 的扩展阈值改为 `autoMin`、`autoMax`。将 B 两处阈值都改为数值 -5 和 10，扩展用 `xm:f`，标准用 `val`。将 B 的扩展方向改为 `rightToLeft`。Excel 对 B 返回方向 -5004，原件为 -5002。重存保留这些声明，同时将 A 列两处范围从 A1:A4 改为 A2:A4，原因未确定。
- **断开关联**。仅将 B 的扩展规则 `id` 首段替换为 `11111111`。B 仍为优先级 2 且隐藏数值，填充变为渐变，轴变为无。重存移除 B 的扩展块和标准规则的关联 ID。
- **第三方生成**。XlsxWriter 3.2.9 在 A1:A3 写入 -4、0、5，启用 `data_bar_2010`、实心、从右向左、负值填充色 #880000、边框色 #333333。Excel 重存保留原有两处声明，包括自动阈值及正负边框色。

### 关联 GUID 的大小写与格式

从[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-data-bars.xlsx)分别生成四份副本，只改动 `sheet1.xml` 中 A1:A4 的关联标识，原值为 `{88197860-81A2-B143-84EB-7D72F25B6B41}`。依次尝试打开并保存，对照重存前后的两处标识和扩展数据条。

| 案例 | 标准规则的 `x14:id` 文本 | 扩展规则的 `id` 属性 | 打开与重存结果 |
| --- | --- | --- | --- |
| 1 | 全小写 | 全小写 | 无修复提示，扩展数据条保留，两处均写回原大写值 |
| 2 | 全小写 | 原值 | 无修复提示，扩展数据条保留，两处均为原大写值 |
| 3 | 去掉花括号 | 去掉花括号 | 等待打开 30 秒超时，无重存件 |
| 4 | 首个 `8` 改为 `G` | 原值 | 等待打开 30 秒超时，无重存件 |

前两例的扩展均保留 `axisPosition="none"` 和 `negativeBarColorSameAsPositive="1"`。后两例无法查看 Excel 窗口，未确认是否弹出修复提示，无法排除案例 3 影响案例 4，也无法判断重存后规则是否保留。

### 颜色节点的省略与额外声明

分别从上述[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-data-bars.xlsx)生成六份独立合成输入，每份只改动 `sheet1.xml` 中一条无 `priority` 的 `x14:dataBar`。按 A 至 F 串行打开、保存并关闭，六份均无修复弹窗。下表列出重存前后的差异，两个区域的标准规则和扩展规则其余声明均未变。

| 案例 | 区域 | 相对原生样张的改动 | 重存相对合成输入的变化 |
| --- | --- | --- | --- |
| A | A1:A4 | 删除 `negativeBarColorSameAsPositive="1"`，仍省略负填充色 | 新增 `<x14:negativeFillColor auto="1"/>` |
| B | B1:B4 | 保留 `axisPosition="middle"`，删除黑色轴线节点 | 新增 `<x14:axisColor auto="1"/>` |
| C | A1:A4 | 保留 `axisPosition="none"`，追加 `<x14:axisColor rgb="FF000000"/>` | 删除该节点 |
| D | B1:B4 | 保留 `border="1"`，删除黑色边框节点 | 新增 `<x14:borderColor rgb="FF000000"/>`，同时将 `<x14:axisColor rgb="FF000000"/>` 改为 `<x14:axisColor auto="1"/>` |
| E | A1:A4 | 省略 `border`，追加 `<x14:borderColor rgb="FF000000"/>` | 删除该节点 |
| F | A1:A4 | 追加 `<x14:fillColor rgb="FF638EC6"/>` | 删除该节点 |

### 读数方法

按单元格查询 `databar format condition 1`。对照组仅重存，两组的标准和扩展 XML 一致。另一次尝试通过通用 `format condition 1` 读取专有属性时报 -1728，随后重存发现 A 的范围变为 A2:A4，原因未确定。该次输出未纳入对照结果。

## 未实测范围

GUID 实验未实测仅属性小写、单个标识内混合大小写、修复后的写出或对象模型读数。未实测 Windows、Web、Strict 原生写出、独立优先级的数据条、畸形结构修复和渲染像素。颜色实验未测负边框色的增删、多项同时改动、对象模型颜色读数或界面显示。
