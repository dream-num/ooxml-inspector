# 线端装饰（`a:headEnd`、`a:tailEnd`）

Excel for Mac 对未设置尺寸和显式设置中等尺寸的箭头均返回中等宽度和长度。原生样张中，前者省略 `w`、`len`，后者写出 `w="med" len="med"`。重新打开并保存后两种写法仍有区别。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.2.2.24、§20.1.8.38、§20.1.8.57 和 Part 1、Part 4 的 `dml-main.xsd` 规定，`a:ln` 在线条连接样式之后、扩展列表之前依次允许 `a:headEnd`、`a:tailEnd`，各零到一次。

两者均使用 `CT_LineEndProperties`，没有子元素。Strict 与 Transitional XSD 中三个属性均可省略，均未声明默认值。

| 属性 | 取值 | Part 1 条款 |
| --- | --- | --- |
| `type` | `none`、`triangle`、`stealth`、`diamond`、`oval`、`arrow` | §20.1.10.33 |
| `w` | `sm`、`med`、`lg`，相对于线宽的装饰宽度 | §20.1.10.34 |
| `len` | `sm`、`med`、`lg`，相对于线宽的装饰长度 | §20.1.10.32 |

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的首张工作表上，用 AppleScript 的 `make new shape line` 从左向右创建四条水平线。起点和终点的横坐标分别为 60 和 260 磅，纵坐标依次为 350、380、410、440 磅。通过 `line format` 分别设置起点和终点装饰。

[线端样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/line-ends.xlsx)中四条直线均写为 `xdr:cxnSp`。下表按添加顺序列出 `xl/drawings/drawing1.xml` 中 `xdr:spPr/a:ln` 下的属性。

| 设置 | `a:headEnd` | `a:tailEnd` |
| --- | --- | --- |
| 起点宽而短的三角形，终点窄而长的椭圆 | `type="triangle" w="lg" len="sm"` | `type="oval" w="sm" len="lg"` |
| 起点 `open_arrowhead`，终点 `stealth arrowhead`，均未设置尺寸 | `type="arrow"` | `type="stealth"` |
| 仅终点为菱形，显式指定中等宽度和长度 | 省略 | `type="diamond" w="med" len="med"` |
| 未设置装饰，整个 `a:ln` 省略 | 省略 | 省略 |

### 边界输入读取与重存

保存前和重新打开脱敏样张后，AppleScript 对第二条线的两端、第三条线的终点都返回 `medium width arrowhead` 和 `medium arrowhead`。第三条线的起点和第四条线的两端均返回 `no arrowhead`。重存后整个绘图 XML 逐字节一致。

## 未实测范围

Windows、Web、Strict 原生输出、图表中的线端、空元素及显式 `type="none"` 的重存未实测。未测量装饰的实际渲染尺寸。
