# 文本框布局声明（`a:bodyPr`）

Excel for Mac 能分别写出调整形状、禁用自动调整、缩放文字三种声明。母本省略了自动调整元素，在对象模型中读到的设置与显式写出 `a:noAutofit` 的样张相同。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.1.2.1.1–4 和 Part 1、Part 4 的 `dml-main.xsd` 定义了 `CT_TextBodyProperties` 及自动调整选项。

- 四边内边距 `lIns`、`tIns`、`rIns`、`bIns` 使用 `ST_Coordinate32`，允许 32 位有符号 EMU 整数或带单位的度量值。列数 `numCol` 为 1–16 的整数，列距 `spcCol` 为非负的 32 位有符号 EMU 整数（§20.1.10.17–18、§20.1.10.42、§20.1.10.64、§22.9.2.15）。
- `horzOverflow` 允许 `overflow`、`clip`，`vertOverflow` 还允许 `ellipsis`。文字方向 `vert` 使用独立枚举（§20.1.10.68、§20.1.10.82–83）。`spcFirstLastPara`、`fromWordArt`、`forceAA`、`upright`、`compatLnSpc` 均为可选布尔属性。
- 子元素依次为 `prstTxWarp`、自动调整选项、`scene3d`、三维文字选项（`sp3d` 或 `flatTx`）、`extLst`，各零到一次。自动调整选项为 `noAutofit`、`normAutofit` 或 `spAutoFit`，三者互斥且无子元素。
- 两版 `CT_TextBodyProperties` 的 `scene3d` 为 [`CT_Scene3D`](scene3d.md#规范)，独立于后续的 `EG_Text3D`。后者在 [`CT_Shape3D`](shape3d.md#规范) 和 `CT_FlatText` 间二选一。`flatTx` 无子元素，可选的 `z` 与 `sp3d/@z` 同为 `ST_Coordinate`，默认 0（§20.1.5.8、§20.1.5.12、§20.1.10.16、§A.4.1）。
- `normAutofit` 的 `fontScale` 和 `lnSpcReduction` 分别表示字体缩放比例和行距缩减比例，默认值分别为 100% 和 0%。Strict 和 Transitional 都接受 `s:ST_Percentage` 字符串（§20.1.10.66、§20.1.10.76、§22.9.2.9）。Transitional 另允许千分之一百分点整数，前者范围为 1000–100000，后者为 0–13200000。两项整数限制只出现在各自的整数分支。

[MS-OI29500 对 §21.1.2.1.3 的说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/d39a4528-75c3-4542-88aa-db874e68085c)指出，判断 Excel 中的自动调整效果还涉及文字样式层级，仅凭 `normAutofit` 省略不能判定最终效果。

ECMA-376 第四版 Part 1 §20.1.9.19、§20.1.10.75 和两版 `dml-main.xsd` 规定 `a:prstTxWarp` 使用 `CT_PresetTextShape`，必须提供 `prst`。两版 `ST_TextShapeType` 均基于 `xsd:token`， 41 个枚举值一致，包含 `textNoShape`。可选的 `a:avLst` 与[预设几何](custom-geometry.md)一样使用 `CT_GeomGuideList`，允许零到多个 `a:gd`，各项必须声明 `name` 和 `fmla`。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 将[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的工作表复制两次，再分别设置三个 `Shape_1` 的 `shape text frame`。下表列出[布局样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/text-body-layout.xlsx)中各绘图文件的 `xdr:txBody/a:bodyPr`。

| 文件 | `wordart auto size` | 自动调整元素 |
| --- | --- | --- |
| `drawing1.xml` | `shape to fit text` | `<a:spAutoFit/>` |
| `drawing2.xml` | `auto size none` | `<a:noAutofit/>` |
| `drawing3.xml` | `text to fit shape` | `<a:normAutofit/>` |

三个文本框均写出 `vertOverflow="clip" horzOverflow="clip"`。第一张表还关闭了自动换行，左、上、右、下边距分别设为 12、4.5、0、6 磅，分两栏，列距 9 磅。保存后得到 `wrap="none" lIns="152400" tIns="57150" rIns="0" bIns="76200" numCol="2" spcCol="114300"`。其余两张表省略了这些属性。

### 边界输入读取与重存

只读打开绘图母本，形状的自动调整模式为 `auto size none`，文件省略自动调整元素。重新打开脱敏布局样张后，三个模式与表中读数一致，第一张表的右边距仍为 0，列数为 2，列距为 9 磅。重存后的三个绘图 XML 均逐字节不变。

## 预设文字变形的架构验证

用 lxml 6.1.1 和 libxml2 2.14.6 分别引入 Strict 和 Transitional 的 `dml-main.xsd`，在对应主命名空间声明类型为 `CT_TextBodyProperties` 的测试根 `a:bodyPr`。以 `a:prstTxWarp` 为唯一子元素，逐个填入 41 个枚举，两版均通过。省略 `prst` 或写入普通形状名 `rect` 均未通过。以下带调整值的片段在两版均通过。

```xml
<a:prstTxWarp prst="textArchUp">
  <a:avLst><a:gd name="adj" fmla="val 10800000"/></a:avLst>
</a:prstTxWarp>
```

## 未实测范围

PowerPoint 打开其他测试副本时超时，无法访问窗口确认状态。此次未实测文字变形的原生写出、重存和显示效果。

未实测 Windows、Web、Strict 原生输出、显式缩放比例与行距缩减、带单位的边距、文本框自身的三维场景、三维文字、平面文字坐标或实际排版。水平和垂直溢出仅观察到 `clip`。
