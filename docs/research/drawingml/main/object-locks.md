# 绘图对象锁定与连接线端点

Excel for Mac 把宽高比锁定写在各对象的非视觉属性下，工作表保护相关的锁定写在锚点的 `xdr:clientData` 上。取消图片宽高比锁定后，样张仍有空的 `a:picLocks`。连接线可以不声明端点。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.5.2.3–9、§20.1.2.2.4–9 与两版 `dml-spreadsheetDrawing.xsd`、`dml-main.xsd` 定义了以下结构。Strict 和 Transitional 的命名空间不同，表中声明的类型和顺序相同。每个对象的非视觉属性容器按顺序包含一个 `xdr:cNvPr` 和一个对象专属元素。

| 对象 | 专属元素 | 可选锁定元素 | 锁定属性 |
| --- | --- | --- | --- |
| 形状 | `xdr:cNvSpPr` | `a:spLocks` | `AG_Locking` 和 `noTextEdit` |
| 图片 | `xdr:cNvPicPr` | `a:picLocks` | `AG_Locking` 和 `noCrop` |
| 连接线 | `xdr:cNvCxnSpPr` | `a:cxnSpLocks` | `AG_Locking` |
| 组合图形 | `xdr:cNvGrpSpPr` | `a:grpSpLocks` | 五项共有属性和 `noRot`、`noUngrp` |
| 图形框架 | `xdr:cNvGraphicFramePr` | `a:graphicFrameLocks` | 五项共有属性和 `noDrilldown` |

§20.1.2.2.11、19、21、31、34 的五类锁定元素都可声明 `noGrp`、`noSelect`、`noChangeAspect`、`noMove`、`noResize`。`AG_Locking` 还包括 `noRot`、`noEditPoints`、`noAdjustHandles`、`noChangeArrowheads`、`noChangeShapeType`。§20.1.2.2.21 中 `noUngrp` 的标题指禁止取消组合，说明文字却提到调整手柄。XSD 只规定布尔声明，本次仅验证重存。

锁定属性与 `cNvSpPr@txBox` 均为可选布尔值，默认 `false`。`cNvPicPr@preferRelativeResize` 和 `clientData@fLocksWithSheet` 默认 `true`。§20.5.2.9 将 `txBox` 标为 DrawingML Main 命名空间，两个版本的 XSD 都将其声明为无前缀的局部属性，下方重存结果也没有前缀。

专属元素内先放可选的锁定元素。仅连接线可在其后依次放 `a:stCxn` 和 `a:endCxn`，各可省略。按 §20.1.2.2.13、36 与 `CT_Connection`，端点必须同时声明目标图形的 `id` 和连接点索引 `idx`，二者均为 0 至 4294967295 的无符号整数。两版 XSD 均接受 `-0` 和上界，拒绝 `-1` 和 4294967296。专属元素和锁定元素各自可在末尾放一个 `a:extLst`，其中的 `a:ext` 必须有 `uri`。上述可选子元素均至多出现一次。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 打开[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)。矩形、图表和图片的 `lock aspect ratio` 依次为假、假、真，只有图片写出 `<a:picLocks noChangeAspect="1"/>`。三个对象的 `locked` 均为真。

新增直线连接符，锁定矩形、图表和连接符的宽高比，取消图片的宽高比锁定。保存为[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/object-locks.xlsx)。脱敏后重新打开，四个对象的 `locked` 均为真，四个锚点均为 `<xdr:clientData/>`。再次保存后 `xl/drawings/drawing1.xml` 逐字节一致。

| 对象 | 重开后 `lock aspect ratio` | 专属元素下的 XML |
| --- | --- | --- |
| 矩形 | 真 | `<a:spLocks noChangeAspect="1"/>` |
| 图表 | 真 | `<a:graphicFrameLocks noChangeAspect="1"/>` |
| 图片 | 假 | `<a:picLocks/>` |
| 直线连接符 | 真 | `<a:cxnSpLocks noChangeAspect="1"/>`，无端点声明 |

另取母本，只把三个对象的 `locked` 改为假。保存后，各锚点均写出 `fLocksWithSheet="0"`，原有宽高比声明不变。

### 边界输入读取与重存

从原生样张分别构造三份合成输入，仅改 `xl/drawings/drawing1.xml`。以下目标声明通过两版 XSD 的对应类型校验，Excel 重存使用 Transitional 输入。

| 合成输入 | 重存结果 |
| --- | --- |
| 在 `cxnSpLocks` 后加入 `<a:stCxn id="2" idx="2"/><a:endCxn id="4" idx="0"/>` | 两端的 ID 和索引均保留 |
| 把矩形放入组合图形，设置 `<a:grpSpLocks noUngrp="1" noChangeAspect="1"/>` | 两个属性均保留，矩形的 `spLocks` 仍独立存在 |
| 形状设置 `txBox="1"`、`noTextEdit="1"`、`noMove="0"`，图片设置 `preferRelativeResize="0"`、`noCrop="1"`，图形框架设置 `noDrilldown="1"` | 省略 `noMove`，其余五个属性保留 |

## openpyxl 3.1.3 实测

用 `load_workbook` 打开原生样张并调用 `save` 另存。绘图中只剩图形框架和图片，框架的 `cNvGraphicFramePr` 为空，图片仍有空的 `a:picLocks`。

## 未实测范围

未实测 Windows 和 Web 版 Excel、Strict 原生写出、通过界面创建组合和连接端点、保护工作表后的编辑限制、连接位置与布局。上述结果只覆盖所列输入和保存操作。
