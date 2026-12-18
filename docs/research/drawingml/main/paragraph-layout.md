# 绘图文本的段落布局

Excel for Mac 将固定行距写成百分之一磅，将倍数行距写成千分之一百分点。带百分号的行距重存后可能损失精度。段落的左右边距和首行缩进使用 EMU，首行缩进可以为负数。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.1.2.2.4、6、7 及 Part 1 和 Part 4 附录 A.4.1 的 `dml-main.xsd` 规定，段落和域均可有自己的 `a:pPr`。其中依次为行距 `lnSpc`、段前间距 `spcBef`、段后间距 `spcAft`、项目符号相关声明、制表位列表 `tabLst`、[默认字符属性](paragraph-defaults.md)及扩展列表。三种间距和制表位列表均可省略，各至多出现一次。

### 间距

Part 1 §21.1.2.2.5、9–12 定义三种间距及其单位。省略行距时，正文以行内最大字号为确定行距的依据。每个间距容器使用 `CT_TextSpacing`，必须二选一且子元素的 `val` 必填。

| 子元素 | Strict | Transitional |
| --- | --- | --- |
| `spcPts` | 0 至 158400 的整数，100 表示 1 磅 | 同 Strict |
| `spcPct` | 带百分号的十进制数 | 同时接受带百分号的写法和 0 至 13200000 的整数，整数 100000 表示 100% |

Part 1 §20.1.10.76–77、§22.9.2.9 和 Part 4 §17.1.2.6、§17.1.2.11–12 对应两种写法。整数范围只约束 Transitional 的 `ST_TextSpacingPercent` 分支。两版 XSD 的 `s:ST_Percentage` 都允许负号和小数，例如 `-1%` 和 `125.0009%`。对两版 XSD 校验时，`13201%` 均通过，整数 `13200001` 均未通过。

### 段落属性与制表位

下列属性均可省略。默认值来自 Part 1 §21.1.2.2.7 的正文。两版 XSD 均未给这些段落属性设置默认值。

| 属性 | 类型与范围 | 正文中的省略语义 |
| --- | --- | --- |
| `marL`、`marR` | 0 至 51206400 的 EMU 整数（§20.1.10.71） | 分别为 347663 和 0 |
| `indent` | −51206400 至 51206400 的 EMU 整数（§20.1.10.69） | −342900 |
| `fontAlgn` | `auto`、`t`、`ctr`、`base`、`b`（§20.1.10.65） | `base` |
| `eaLnBrk`、`latinLnBrk`、`hangingPunct` | XML 布尔值 | 前两项为真，末项为假 |

`defTabSz` 和制表位的 `pos` 使用 `ST_Coordinate32`（§20.1.10.17–18、§22.9.2.15），允许 32 位有符号 EMU 整数或带 `mm`、`cm`、`in`、`pt`、`pc`、`pi` 单位的度量值。`tabLst` 可含 0 至 32 个 `tab`。相对左边距的位置 `pos` 和对齐方式 `algn` 均可省略，省略时由应用确定。`algn` 的取值为 `l`、`ctr`、`r`、`dec`（§21.1.2.2.13–14、§20.1.10.79）。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 读写[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)第一张工作表上 `Shape_1` 整段文字的 `paragraph format`。母本中 `a:pPr` 只有 `algn="ctr"`，对象模型读到 1 倍行距、段前段后均为 0 磅。

制作[间距样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/paragraph-spacing.xlsx)时复制工作表一次。分别设置 `line rule within/before/after` 和对应的 `space` 值。脱敏重开后，六项读数与设置一致。

| 工作表 | 三项 line rule | 行距 | 段前 | 段后 | 文件按相同顺序写出 |
| --- | --- | --- | --- | --- | --- |
| 1 | 假 | 18.25 磅 | 6.75 磅 | 3.5 磅 | `spcPts` 分别为 1825、675、350 |
| 2 | 真 | 1.25 行 | 0.5 行 | 0.75 行 | `spcPct` 分别为 125000、50000、75000 |

[缩进样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/paragraph-indents.xlsx)的左、右及首行缩进分别设为 18、9、−4.5 磅，基线居中，东亚断行关闭，悬挂标点开启，`word wrap` 关闭。重开后各项读数与设置一致。文件写出以下声明。

```xml
<a:pPr marL="228600" marR="114300" indent="-57150" algn="ctr"
       eaLnBrk="0" fontAlgn="ctr" hangingPunct="1"/>
```

单独将 `east asian line break level` 设为假，或单独将 `word wrap` 设为假，均只增加 `eaLnBrk="0"`。单独将 `word wrap` 设为真时增加 `eaLnBrk="1"`。这三种操作均未写出 `latinLnBrk`。

两份样张脱敏后重开并另存，三份绘图 XML 均逐字节不变。用 openpyxl 3.1.3 另存这两份样张，三个绘图均未保留原有的 `xdr:sp` 形状。

### 边界输入读取与重存

每次只修改一份副本中首个形状的 `a:pPr`。下列八份合成输入的段落属性均通过 Transitional XSD 校验。前两份改动间距样张的第二张表，其余改动缩进样张的第一张表。

| 单项改动 | 读数与重存结果 |
| --- | --- |
| 将行距 `spcPct` 从 125000 改为 `125%` 或 `125.0009%` | 两者都读到 1.25 行，均重存为 125000 |
| 添加 `latinLnBrk="1"` 或 `latinLnBrk="0"` | 两个断行脚本属性均读到假。重存保留各自的 `latinLnBrk`，`eaLnBrk` 仍为 0 |
| 添加 `defTabSz="457200"` 或 `defTabSz="36pt"` | 均重存为 457200 |
| 添加空的 `tabLst` | 保留空列表 |
| 添加四个 `tab`，位置依次为 228600、457200、685800、914400，对齐依次为 `l`、`ctr`、`r`、`dec` | 四项的位置、对齐和顺序均保留 |

**待维护者确认**的范围限于将脚本读数解释为有效布局时的依据。母本省略左右边距、首行缩进、基线对齐及悬挂标点时，对象模型分别读到 0、0、0、自动和真。部分读数与正文给出的省略值不同，单份母本无法确定继承或环境的影响。两个断行脚本属性的读数也无法区分以上两份 `latinLnBrk` 输入。

## 未实测范围

未实测 Windows、网页版、原生 Strict、域内布局、图表布局的原生写出、制表位与 `latinLnBrk` 的原生设置、极端值重存及实际排版。百分号输入只验证了表中两例，未推断通用舍入规则。
