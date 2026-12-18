# 图表样式编号与回退声明

同一张图表在 Excel for Mac 中读到样式 12，文件里可能只有直接声明的 `c:style`，也可能同时写有扩展编号 112 和回退编号 12。本次两种输入重存后仍能区分。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.29、§21.2.2.202 及 Part 1、Part 4 的 `dml-chart.xsd` 规定，`chartSpace` 的 `style` 可省略，至多出现一次，位于 `roundedCorners` 之后、`clrMapOvr` 之前。`val` 必填，按 `unsignedByte` 限定为 1–48。[Strict 和 Transitional](./chart.md#规范) 的图表命名空间不同，这些约束相同。

Part 3 §10.2.1–3 定义了 `mc:AlternateContent`。一个或多个 `Choice` 之后可以有一个 `Fallback`。每个 `Choice` 的无前缀属性 `Requires` 列出选择该分支必须理解的命名空间前缀，用空白分隔。每个前缀都必须在当前 `Choice` 的作用域内绑定。`AlternateContent` 的直接子元素只能是 `Choice` 或 `Fallback`，图表样式须放在分支内。消费者按文档顺序取第一个满足条件的分支，均不满足时使用回退内容（如有）。

[MS-ODRAWXML §2.2.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1412a3ef-0c28-46f3-aa69-5d80813e059f) 在 `chartSpace` 下用这种结构扩展样式。`Choice` 包含 `c14:style`，`Fallback` 包含标准 `c:style`。按 [§5.10 的扩展架构](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/070bea84-2201-463c-aeaa-cf258492b5b5)，`c14` 对应 `http://schemas.microsoft.com/office/drawing/2007/8/2/chart`，`val` 必填，范围为 101–148。[§2.7.3.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/d3a2d9da-8f0b-4086-89a2-5906d2d87f96) 要求同一图表中的标准样式存在，编号等于扩展编号减 100。[§3.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/a8722d21-59e8-41f2-a856-a9db564e0a76) 给出 102 与 2 的示例。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

[四张图表的原始工作簿](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx) 中，AppleScript 读取各图表的 `chart style` 均为 2，文件均写出 102 和 2。在副本中逐图设置属性并保存为[图表样式样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-styles.xlsx)。下表为各图表设置后和重新打开时的读数，以及两次保存的 XML 编号。四组都满足规范中的差值要求。

| 图表 | 设置值 | 设置后与重开读数 | Choice 中的 c14:style | Fallback 中的 c:style |
| --- | ---: | ---: | ---: | ---: |
| 柱形图 | 1 | 1 | 101 | 1 |
| 折线图 | 12 | 12 | 112 | 12 |
| 饼图 | 35 | 35 | 135 | 35 |
| 散点图 | 48 | 48 | 148 | 48 |

在原始工作簿的另一副本中，按相同顺序将属性设为 101、112、135、148，四次均返回错误 `-10006`。保存后四张图仍为 102 和 2。这组结果只涉及 AppleScript 赋值。

### 边界输入读取与重存

以图表样式样张为母本，合成输入只改两处。第一张图将整个样式分支替换为直接子元素 `<c:style val="12"/>`。第二张图将扩展命名空间前缀和 `Requires` 一起从 `c14` 改为 `alt`。两张图的对象模型均读到 12。重存后第一张仍为直接声明，第二张仍为 112 和 12，前缀和 `Requires` 变回 `c14`。

在图表样式样张的三个独立副本中，保持 `xl/charts/chart2.xml` 的 `c14:style` 为 112，分别保留回退编号 12、删除整个 `mc:Fallback`、将回退编号改为 10。三份文件都直接打开，重存后都写出 112 和 12。缺失和不匹配的回退没有原样保留。

## 未实测范围

未实测 Windows、网页版、Strict 写出、前缀未绑定、样式放在分支外、多重或嵌套分支，以及图表的显示效果。
