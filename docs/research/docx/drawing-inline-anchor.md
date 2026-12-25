# WordprocessingML 行内绘图与浮动锚点（`wp:inline`、`wp:anchor`）

`w:drawing` 在文本片段中标出绘图位置，行内对象参与行高计算，浮动对象另有参照位置、层次与环绕方式。Word 重存时保留了文本片段内包住完整绘图的兼容分支，却将绘图内部的分支改写成单个行内对象。两套 XSD 均允许省略锚点的 `simplePos` 属性，本次 Word 在省略它时弹出打开错误。

## 规范

### 命名空间与绘图位置

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §17.3.2.25、§17.3.3.9、§20.4 及 Part 1、Part 4 附录 A.1、A.4.1、A.4.2、A.4.4、A.5.1 定义以下结构。`w`、`r` 见[主文档](./document.md)。下表为两套 XSD 的目标命名空间。

| 前缀 | Transitional | Strict |
| --- | --- | --- |
| `wp` | `http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing` | `http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing` |
| `a` | `http://schemas.openxmlformats.org/drawingml/2006/main` | `http://purl.oclc.org/ooxml/drawingml/main` |
| `pic` | `http://schemas.openxmlformats.org/drawingml/2006/picture` | `http://purl.oclc.org/ooxml/drawingml/picture` |
| `c` | `http://schemas.openxmlformats.org/drawingml/2006/chart` | `http://purl.oclc.org/ooxml/drawingml/chart` |

[文本片段](./paragraph-and-run.md)的 `w:r` 在可选属性之后可多次放置 `w:drawing`。每个 `CT_Drawing` 内是可重复的选择组（`1..*`），每次选择 `wp:anchor` 或 `wp:inline`，两分支均为 `0..1`。因而单个绘图内的空序列与多个对象都能匹配 XSD。§17.3.3.9 以单个绘图对象描述该位置，未说明应用如何重存上述两种边界。

### 行内与浮动对象的顺序

Part 1 §20.4.2.1–§20.4.2.20、§20.4.3.1–§20.4.3.7 与两套 XSD 的 `CT_Inline`、`CT_Anchor` 规定以下顺序。表中“必需”均为恰好一次，“可选”均为 `0..1`。除 `r:` 等显式前缀外，绘图属性均无命名空间。

| 按顺序排列的子元素 | 行内 | 浮动 | 内容 |
| --- | --- | --- | --- |
| `wp:simplePos` | 无 | 必需 | 必填坐标 `x`、`y`，简单定位时相对页面左上角 |
| `wp:positionH`、`wp:positionV` | 无 | 各必需 | 各自必填 `relativeFrom`，内部在 `wp:align` 与 `wp:posOffset` 中选一项 |
| `wp:extent` | 必需 | 必需 | 对象本身的宽高 `cx`、`cy` 均必填 |
| `wp:effectExtent` | 可选 | 可选 | 必填 `l`、`t`、`r`、`b`，记录效果在四边增加的范围 |
| `EG_WrapType` | 无 | 必需 | 从下述五种环绕方式中选一个元素 |
| `wp:docPr` | 必需 | 必需 | 必填无符号 32 位整数 `id` 和字符串 `name`。正文要求标识在文档中唯一。可选 `descr`、`title`、`hidden`，后者默认假 |
| `wp:cNvGraphicFramePr` | 可选 | 可选 | 依次可含 `a:graphicFrameLocks`、`a:extLst` 各一次 |
| `a:graphic` | 必需 | 必需 | 恰好一个 `a:graphicData` |

依据 §20.1.10.16、§20.1.10.21、§20.1.10.41，`extent` 用 `ST_PositiveCoordinate`，整数范围含 0 至 27273042316900，单位为 EMU（每英寸 914400）。`simplePos` 坐标与 `effectExtent` 用 `ST_Coordinate`，无单位整数范围为 −27273042329600 至 27273042316900 EMU，也可用带单位的 `ST_UniversalMeasure`。`posOffset` 是有符号 32 位整数，单位为 EMU。

两种对象均可带 `distT`、`distB`、`distL`、`distR`（无符号 32 位整数，EMU）。行内排版忽略这些文字间距。浮动对象的环绕元素若另有相应间距，则优先使用环绕元素上的值。

### 锚点属性、定位和环绕

`wp:anchor` 必填 `relativeHeight`（无符号 32 位整数）和四个布尔属性 `behindDoc`、`locked`、`layoutInCell`、`allowOverlap`，分别控制是否置于文字后、锁定锚点、在表格单元格内布局和允许重叠。`behindDoc` 相同时 `relativeHeight` 越大越靠前，前景对象位于背景对象之上。可选 `hidden` 省略时可见，另一个可选属性 `simplePos` 为真才启用同名子元素的定位，省略时不使用简单定位。即使不用简单定位，XSD 也要求同名子元素存在。上述布尔值接受 `true`、`false`、`1`、`0`。

| 方向 | `relativeFrom` | `wp:align` 文本 |
| --- | --- | --- |
| 水平 | `margin`、`page`、`column`、`character`、`leftMargin`、`rightMargin`、`insideMargin`、`outsideMargin` | `left`、`right`、`center`、`inside`、`outside` |
| 垂直 | `margin`、`page`、`paragraph`、`line`、`topMargin`、`bottomMargin`、`insideMargin`、`outsideMargin` | `top`、`bottom`、`center`、`inside`、`outside` |

- `wp:wrapNone` 为空，不绕排文字，前后层次仍由 `behindDoc` 决定。
- `wp:wrapSquare` 按矩形绕排，允许四边间距。`wp:wrapTopAndBottom` 只在上下排文字，允许上下间距。两者各可含一个 `wp:effectExtent`。
- `wp:wrapTight`、`wp:wrapThrough` 允许左右间距，均要求一个 `wp:wrapPolygon`，内含一个 `wp:start` 和至少两个 `wp:lineTo`，各点必填 `x`、`y`。后者允许文字进入轮廓左右极值之间的空隙。
- `wrapSquare`、`wrapTight`、`wrapThrough` 均必填 `wrapText`，取 `bothSides`、`left`、`right`、`largest`。界面操作见 [Microsoft Support 的图片环绕说明](https://support.microsoft.com/en-us/word/training/wrap-text-around-a-picture-in-word)。

### 图形数据与关系

Part 1 §20.1.2.2.16–§20.1.2.2.17 及 `CT_GraphicalObjectData` 要求 `a:graphicData/@uri`（`xsd:token`），允许 `0..*` 个通配子元素，`processContents="strict"`。这项通配校验要求与包的 Strict 变体是不同概念。下述输入用载荷的命名空间 URI 作为 `uri`。标准关系类型在 Transitional 的 `http://schemas.openxmlformats.org/officeDocument/2006/relationships` 或 Strict 的 `http://purl.oclc.org/ooxml/officeDocument/relationships` 后拼接 `/image` 或 `/chart`。正文绘图的关系标识在主文档关系中查找。

| 载荷 | 声明与目标 |
| --- | --- |
| 图片 | Part 1 §15.2.14、§20.2.2.5、§20.1.8.13，Part 4 §13.1.14。`pic:pic` 依次含 `pic:nvPicPr`、`pic:blipFill`、`pic:spPr` 各一份。嵌入图片用 `pic:blipFill/a:blip/@r:embed` 引用 `image` 关系。XSD 中 `r:embed` 和外链用的 `r:link` 均可选，默认空串 |
| [标准图表](../drawingml/chart.md) | Part 1 §14.2.1、§21.2.2.26–§21.2.2.27，Part 4 §12.1.1。全局 `c:chart` 的 `r:id` 必填，按 `chart` 关系找到 `c:chartSpace`，内容类型为 `application/vnd.openxmlformats-officedocument.drawingml.chart+xml`。其内部同名 `c:chart` 承载图表定义。**规范与 XSD 存在差异**：§14.2.1 规定 WordprocessingML 图表数据应存放在嵌入的 SpreadsheetML 包中，而两套图表 XSD 均将 `c:externalData` 设为可选并允许仅使用字面数据 `c:numLit` |
| [扩展图表](../drawingml/chart-ex.md) | [MS-ODRAWXML §2.1.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/5d0d453e-adac-43be-a797-59b9916593dd)、[§2.24.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/820c131d-ab7c-42c1-8286-3373e44b6a76)、[§5.22](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e)。`cx` 为 `http://schemas.microsoft.com/office/drawing/2014/chartex`，全局 `cx:chart` 必填 `r:id`，扩展 XSD 引用 2006 年关系命名空间。关系类型为 `http://schemas.microsoft.com/office/2014/relationships/chartEx`，目标根为 `cx:chartSpace`，内容类型为 `application/vnd.ms-office.chartex+xml` |

### 兼容分支的位置

Part 3 §10.2.1–§10.2.3、§13 规定 `mc` 绑定到 `http://schemas.openxmlformats.org/markup-compatibility/2006`。`mc:AlternateContent` 内依次为一个或多个 `mc:Choice` 和至多一个 `mc:Fallback`。按顺序选择首个能理解其 `Requires` 所列全部前缀对应命名空间的分支。无匹配时取回退内容，无回退则为空。用选中分支的内容替换整个容器后，才按所在位置核对内容模型。

- 在 `w:r` 下，各分支可放完整的 `w:drawing`，也可用其他合法的文本片段内容回退。
- 在 `w:drawing` 下，各分支可直接放 `wp:inline` 或 `wp:anchor`。此处再套 `w:drawing` 不符合替换后的内容模型。

该规则描述消费时的选择，未规定重存必须保留哪些未选分支。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

### 原生写出

以下均为合成输入经 Word 原生重存。沿用[主文档的 Transitional 最小包](./document.md)，唯一段落内仅放一个 `w:r`，初始仅含一个 `w:drawing`。按上表添加内部关系和内容类型。用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh)串行打开独立副本，核对路径、只读状态、段落数和模态框，标脏保存、关闭，再比较 XML。成功组均可写、1 段，打开期间未捕获模态框。

行内图片以 `im` 指向 `media/image1.png`（1 × 1 像素红色 RGB，`image/png`）。绘图内容如下，命名空间声明略。

```xml
<wp:inline>
  <wp:extent cx="914400" cy="914400"/>
  <wp:docPr id="1" name="D"/>
  <a:graphic>
    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <pic:pic>
        <pic:nvPicPr><pic:cNvPr id="2" name="P"/><pic:cNvPicPr/></pic:nvPicPr>
        <pic:blipFill><a:blip r:embed="im"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
        <pic:spPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </pic:spPr>
      </pic:pic>
    </a:graphicData>
  </a:graphic>
</wp:inline>
```

浮动图片沿用同一图片和 `docPr`、`a:graphic`，将外层改为下列锚点，注释处放入这两个元素。

```xml
<wp:anchor simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
  <wp:simplePos x="0" y="0"/>
  <wp:positionH relativeFrom="column"><wp:posOffset>127000</wp:posOffset></wp:positionH>
  <wp:positionV relativeFrom="paragraph"><wp:posOffset>254000</wp:posOffset></wp:positionV>
  <wp:extent cx="914400" cy="914400"/>
  <wp:wrapSquare wrapText="bothSides"/>
  <!-- 此处与行内图片共用相同的非视觉属性和图形数据 -->
</wp:anchor>
```

标准图表沿用行内图片的外框，把 `uri` 换成表中 Transitional 的 `c` 命名空间，载荷换成 `<c:chart r:id="ch"/>`。关系 `ch` 指向 `charts/chart1.xml`，唯一序列位于 `c:chartSpace/c:chart/c:plotArea/c:pieChart/c:ser`，`idx`、`order` 均为 0，`val/numLit` 中 `ptCount=2`，索引 0、1 的值依次为 1、2，无嵌入工作簿（该合成输入满足 XSD 但未满足 §14.2.1 嵌入工作簿要求，本机 Word 仍可无报错打开并重存）。

三份重存均补入 `w:rPr/w:noProof`、四边为 0 的 `wp:effectExtent`、空 `wp:cNvGraphicFramePr` 以及 `wp14:anchorId`、`wp14:editId`。外框尺寸、`docPr` 标识与名称不变。

| 输入 | 重存结构与关系 |
| --- | --- |
| 行内图片 | 保留 `wp:inline`，四边间距均写 0，`r:embed="rId4"`，目标仍为 `media/image1.png` |
| 浮动图片 | 保留 `wp:anchor`、定位、五个必填属性和方形环绕。上下间距 0，左右各 114300 EMU，图片关系同上 |
| 行内饼图 | 四边间距均写 0，直接写 `w:r/w:drawing/wp:inline/a:graphic/a:graphicData/c:chart`，`r:id="rId4"` 指向 `charts/chart1.xml`，无兼容分支。图表 Part 保留两个点，补入 `c:lang val="zh-CN"`、`c:style val="2"` 和 `c:formatCode` 文本 `General` 等 |

### 边界输入读取与重存

兼容分支组同时加入上述饼图和图片。唯一 `Choice` 放饼图，`Fallback` 放图片。外层组在 `w:r` 下包两份完整绘图，内层组在一个 `w:drawing` 下包两个行内分支。每组分别测试 `Requires="cx1"`（绑定到 `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex`）和 `Requires="u"`（绑定到 `urn:unknown`）。这里的能力声明与载荷分开控制，饼图始终为标准图表。

| 分支所在位置 | 要求 `cx1` | 要求 `u` |
| --- | --- | --- |
| `w:r` 下 | 保留两分支，图表引用改为 `rId4`，回退图片仍为 `im` | 保留两分支，图表引用仍为 `ch`，回退图片改为 `rId4` |
| `w:drawing` 下 | 只写回行内图表，保留图表关系，图片关系消失 | 只写回行内图片，保留图片关系，图表关系消失 |

下表中的“打开错误”表示脚本捕获 `error`，文字为“Word 在试图打开文件时遇到错误”，点“确定”后无重存件。除明确记录恢复提示的组外，这些错误前未捕获恢复询问。

| 相对基线的改动 | 观察 |
| --- | --- |
| 浮动图片仅删可选属性 `simplePos="0"`，保留同名子元素 | 两次均为打开错误 |
| 浮动图片仅删 `wp:simplePos` 子元素，或仅删 `locked` 属性（两份） | 均违反 XSD，均为打开错误 |
| 行内图片仅清空 `w:drawing`，保留图片关系 | 打开错误 |
| 在同一 `w:drawing` 内重复行内图片，第二份外层和图片标识改为 3、4 | 首次 18 秒内未取得文档且未捕获模态框，复核无残留窗口，改用 45 秒轮询重试捕获打开错误 |
| 上一组改为同一 `w:r` 内两个并列的 `w:drawing` | 成功重存为两个 `w:r`，各含一个绘图，外层标识分别为 1、3 |
| 保留饼图引用，删除图表关系与目标 | 先提示发现无法读取的内容、询问是否恢复（`repair`），选“否(N)”后出现打开错误 |
| 将图表改成下述扩展图表，分别直接放入行内对象、放在外层或内层兼容分支中 | 三份均为打开错误，未得到扩展图表重存件 |

扩展图表组只取[混合图表样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-mixed.xlsx)的 `xl/charts/chartEx1.xml` 原文，作为 `word/charts/chartEx1.xml`。用上述扩展关系、内容类型、`cx` 命名空间 URI 和 `<cx:chart r:id="ex"/>`，兼容分支要求 `cx1`，回退为行内图片。未移植工作簿及图表出向关系。另将数值维度公式换为含 1、3、5 三点的 `<cx:lvl ptCount="3">`（三个 `cx:pt` 的 `idx` 分别为 0、1、2），移除系列名称公式，三种位置仍报打开错误。该结果仅覆盖这些合成组合，不能确定失败原因或推断 Word 对原生 ChartEx 的支持范围。

省略 `simplePos` 属性、空绘图、同一绘图内两个行内对象均符合相应 XSD 内容模型，却未得到 Word 重存件，**这些差异需维护者确认**。兼容分支的保留差异仅以关系和 XML 为证，不能据此推断任意载荷或任意命名空间的处理方式。

## 未实测范围

Word 界面插入图片、创建标准及扩展图表、完整扩展图表工作簿、外链图片、其他环绕模式的排版、图表显示及编辑、接受恢复后的内容和非阻塞提示均未实测。Strict 读写、其他语言环境、Windows 版和网页版 Word 未实测。
