# 图表底面、墙面与图片选项

Excel for Mac 在三维柱形图中分别写出底面、侧墙和后墙的厚度。系列和数据点也各有独立的图片选项。系列使用 `stackScale` 时，文件可以省略堆叠单位，也可以显式写出小数。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2、附录 A.5.1 和 Part 4 的 `dml-chart.xsd` 对应规则如下。

| 元素 | Part 1 条款 | 结构与取值 |
| --- | --- | --- |
| `floor`、`sideWall`、`backWall` | §21.2.2.69、§21.2.2.191、§21.2.2.11 | 在 `chart` 的 `view3D` 与 `plotArea` 之间依次出现，每种可省略，至多一次。`CT_Surface` 依次允许 `thickness`、`spPr`、`pictureOptions`、`extLst`，均可选且不重复 |
| `thickness` | §21.2.2.206、§21.2.3.59–60 | 必填 `val`。Strict 要求一串数字后接百分号，Transitional 另允许无符号 32 位整数 |
| `pictureOptions` | §21.2.2.138、§A.5.1 | 直接父类型可以是 `CT_Surface`、`CT_BarSer`、`CT_AreaSer` 或 `CT_DPt`。依次允许下列三个开关、图片格式和堆叠单位，五项均可选且不重复 |
| `applyToFront`、`applyToSides`、`applyToEnd` | §21.2.2.1–3 | 分别控制正面、侧面和端面。元素存在时省略 `val` 表示真 |
| `pictureFormat`、`pictureStackUnit` | §21.2.2.137、§21.2.2.139、§21.2.3.35–36 | 出现时均需 `val`。格式允许 `stretch`、`stack` 或 `stackScale`。单位是大于零的浮点数。`stackScale` 的缩放说明不适用于墙面和底面 |

### Office 补充说明

[MS-OI29500，2026-08-18 版](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-OI29500/%5bMS-OI29500%5d-260818.docx) §2.1.1434、§2.1.1470 与 §2.1.1552 要求相应的底面和墙面属于三维图表。§2.1.1558 将厚度限制为不超过 100，计算基准为三维图表高度和宽度中的较小值。ECMA §21.2.2.206 则以绘图区体积的最大维度为基准。

§2.1.1517 规定，只有 `pictureFormat` 为 `stackScale` 时才允许写 `pictureStackUnit`，否则图表加载失败。XSD 没有这一组合约束。同级 `spPr` 没有 `blipFill` 时，Office 忽略图片选项。底面上的堆叠单位也会被忽略。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 操作[原生图表样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx)的独立副本。仅将第一张图改为三维簇状柱形图时，三个面的厚度读数均为 0，文件分别显式写出 `<c:thickness val="0"/>`。

在[带填充的三维柱形图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-surfaces.xlsx)中，对象模型读数与图表 XML 如下。

| 位置 | 操作和读数 | XML 声明 |
| --- | --- | --- |
| 底面 | 厚度 7，画布纹理，拉伸 | `thickness` 为 `7`，`spPr` 中有 `a:blipFill/a:tile`，`pictureFormat` 为 `stretch` |
| 侧墙、后墙 | 厚度分别为 4、12，填充色分别为 `54A2BE`、`D2E7EE` | 同值的裸整数和 `a:srgbClr` |
| 第一个系列 | 画布纹理，按单位堆叠，正面、侧面、端面开关依次为真、假、真 | 写出 `<c:applyToSides val="0"/>`，其余两个开关省略，`pictureFormat` 为 `stackScale` |
| 第二个数据点 | 牛仔布纹理，堆叠，端面关闭 | `dPt/idx` 为 1，侧面和端面开关都写为 0，`pictureFormat` 为 `stack` |

通过 AppleScript 设置系列的 `picture unit` 为 2.5，随后读到 1.0，XML 未写出 `pictureStackUnit`。另一个副本在设置数据点后再次设置同一单位，读数仍为 1.0。脱敏后的样张重新打开并重存，三个面的厚度、两面墙的颜色、系列和点的图片格式读数不变。三个面及系列、点的图片选项 XML 字节一致。

另将母本的第一张图改为三维面积图，给第一个系列和后墙设置画布纹理与堆叠格式。系列读数为堆叠，两处都写出 `pictureFormat` 为 `stack`。

### 边界输入读取与重存

从带填充的三维柱形图样张分别制作两个 Transitional 副本。

- 在系列的 `stackScale` 后添加 `<c:pictureStackUnit val="2.5"/>`。打开后系列单位读数为 2.5，重存仍保留 2.5。
- 只把底面厚度的 `val="7"` 换成 `val="7%"`。两种写法都符合 Transitional XSD，后者打开时出现内容恢复提示。选择“否”，未获得重存结果。

## 未实测范围

未实测其他平台和版本、Strict 原生写出、异常文件修复、无图片填充时的显示效果、厚度的几何基准、超过 100 的厚度或与堆叠单位冲突的格式组合。
