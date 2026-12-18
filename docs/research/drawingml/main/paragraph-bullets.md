# 绘图段落的项目符号与编号

Excel for Mac 把 125% 的项目符号大小写成 `<a:buSzPct val="125000"/>`。ECMA-376 第四版的两版 XSD 都要求该属性带百分号。把输入改为 `125%` 后，Excel 读到相同的大小，重存时又写成整数。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.1.2.2.7、§21.1.2.4.1–11 与 Part 1、Part 4 附录 A.4.1 的 `dml-main.xsd` 定义四组声明。在 `a:pPr` 中，四组按下表顺序出现，位于段后间距之后和制表位列表之前。每组都可以省略，组内至多选择一个元素。颜色、大小和字体不要求同时声明项目符号。

| 组 | 选择与约束 |
| --- | --- |
| 颜色 | `buClrTx` 跟随文字，`buClr` 必须包含一个颜色元素 |
| 大小 | `buSzTx` 跟随文字，`buSzPct` 指定相对大小，`buSzPts` 指定字号。后两者的 `val` 必填，字号为 100 至 400000 的整数，单位是百分之一磅（§20.1.10.67） |
| 字体 | `buFontTx` 跟随文字，`buFont` 使用[字体声明](text-fonts.md)，必填 `typeface` |
| 项目符号 | `buNone` 显式取消，`buChar` 指定字符，`buAutoNum` 指定编号，`buBlip` 指定图片 |

三个跟随文字的元素与 `buNone` 均为空内容。`buChar.char` 是必填的 `xsd:string`，XSD 没有限定字符串长度。`buAutoNum.type` 必填，两版 XSD 的 `ST_TextAutonumberScheme` 均列出 41 个值。`startAt` 可省略，默认 1，显式值为 1 至 32767 的整数（§20.1.10.60、62）。`buBlip` 必须含一个 `a:blip`。该子元素的 `r:embed` 和 `r:link` 引用所属部件的关系，二者及压缩状态 `cstate` 均可省略（§20.1.8.13）。

### 相对大小的两种写法

- Part 1 §20.1.10.61、§21.1.2.4.9 规定 `ST_TextBulletSizePercent` 为 25% 至 400% 的整百分数，必须带百分号，允许前导零。Strict 与 Transitional 的 `CT_TextBulletSizePercent.val` 都直接引用此类型。
- Part 1 §20.1.10.86 与 Part 4 §17.1.2.14–15 另有联合类型 `ST_TextBulletSize`。Transitional 为该联合增加了 `ST_TextBulletSizeDecimal`，范围 25000 至 400000，以千分之一百分点为单位。但上述属性没有引用这个联合类型。
- 微软的 [buSzPct 说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/7d31ebc1-a52e-4e29-975b-99e32babe803)和 [buSzPts 说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/1da3efd7-97b3-49a0-96ea-8377e149177f)均要求提供 `val`。这两条说明没有给出相对大小的整数写法。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 将[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)第一张工作表复制三次，分别设置各表 `Shape_1` 的段落项目符号。下表对应[四表样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/paragraph-bullets.xlsx)中各表首个形状的 `a:pPr`。

| 工作表 | 设置 | 重开后的读数与 XML |
| --- | --- | --- |
| 1 | 阿拉伯数字加句点，从 4 开始 | 起始值和当前编号均为 4，写出 `<a:buAutoNum type="arabicPeriod" startAt="4"/>` |
| 2 | 普通无编号符号 | 跟随文字颜色和字体，相对大小为 1。只写出 `<a:buChar char="•"/>` |
| 3 | 无编号符号，Arial，RGB(111, 35, 198)，相对大小 1.25 | 名称、颜色和相对大小与设置一致。跟随文字颜色和字体均为假，声明见下方 |
| 4 | 取消符号 | 类型为无，写出 `<a:buNone/>` |

第三张表的四组声明如下。

```xml
<a:buClr><a:srgbClr val="6F23C6"/></a:buClr>
<a:buSzPct val="125000"/>
<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/>
<a:buChar char="•"/>
```

在母本上单独设置普通无编号符号和相对大小，0.25、1.255、4 分别写成 25000、125500、400000。两版 XSD 均拒绝上面的 `125000`，均接受 `125%` 和 `025%`，拒绝 `125.5%`。这是规范与原生 Transitional 写出的差异。

脱敏后重开四表样张并另存，四份绘图 XML 逐字节一致。用 openpyxl 3.1.3 另存样张，四个绘图均未保留原有的 `xdr:sp` 形状。

### 边界输入读取与重存

每次使用四表样张的独立副本，只修改相应工作表中的一项声明。八个改动后的目标段落均通过 Transitional XSD 校验。

| 合成输入 | 读数及重存结果 |
| --- | --- |
| 第一张表移除 `startAt` | 读到起始值 1，重存仍省略该属性 |
| 第二张表把圆点替换为 `◆` | `bullet character` 返回 `missing value`，文件保留 `◆` |
| 第二张表在 `buChar` 前添加 `<a:buSzPts val="1400"/>` | 保留固定字号，脚本的 `relative size` 仍为 1 |
| 第二张表在 `buChar` 前分别添加 `buClrTx`、`buSzTx` 或 `buFontTx` | 三份文件各自保留添加的空元素 |
| 第二张表用 `buBlip` 包裹 `<a:blip r:embed="rId2"/>` 替换圆点 | 读到图片项目符号。重存后关系 ID 变为 `rId1`，前后均指向 `xl/media/image1.png`，图片字节一致 |
| 第三张表将 `buSzPct.val` 改为 `125%` | 读到 1.25，重存为 125000 |

在母本上通过 AppleScript 给普通无编号符号设置 `bullet character` 为字符串 `◆` 时，读数也为 `missing value`，写出的仍为圆点。**待维护者确认**的范围限于把脚本读数或整数写出规律推广到其他环境。这些观察无法确定其他版本的写出方式。

## 未实测范围

未实测 Windows、网页版、Strict 原生写出、完整编号序列的显示、字体替代、图片效果及图表和域内项目符号的原生设置。图片、固定字号和显式跟随文字的三种声明仅验证了合成输入的读取与重存。
