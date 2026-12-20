# 内阴影

PowerPoint for Mac 重存时，图表系列的内阴影省去了显式为零的半径、距离和方向，图表样式中的内阴影保留了这三个零值。检查声明差异时需要分别读取两处。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.26、§20.1.8.40 及 Part 1、Part 4 的 `dml-main.xsd` 规定，`a:effectLst` 中的 `a:innerShdw` 可出现零次或一次，排在发光之后、[外阴影](outer-shadow.md)之前。两种阴影可以共存。

`CT_InnerShadowEffect` 必须有一个颜色声明。可选属性 `blurRad`、`dist` 为 0 到 27273042316900 的 EMU 整数，`dir` 为 0 到 21599999 的整数，单位为 1/60000 度。三项默认值均为 0。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 边界输入读取与重存

从[图表关系实验](../../pptx/chart-relationships.md#边界输入读取与重存)中关系地址为 `2012` 的饼图输入制作三份副本。在 `ppt/charts/chart1.xml` 的 `c:ser/c:order` 后插入 `c:spPr`，在 `ppt/charts/style1.xml` 的 `cs:dataPoint/cs:spPr` 末尾追加相同的效果列表。系列用下例中的 `accent1`，样式改用 `phClr`。

```xml
<a:effectLst>
  <a:innerShdw blurRad="114300"><a:schemeClr val="accent1"/></a:innerShdw>
</a:effectLst>
```

三份文件都能打开并重存，两处配色声明均保留。

| 两处输入的属性 | 重存后的系列 | 重存后的样式 |
| --- | --- | --- |
| 仅 `blurRad="114300"` | 保留原属性 | 保留原属性 |
| `blurRad="0" dist="0" dir="0"` | 保留内阴影，省去三个属性 | 保留三个零值 |
| `blurRad="63500" dist="50800" dir="13500000"` | 保留三个值 | 保留三个值 |

## 未实测范围

未验证渲染、Strict 原生输出、非法值的修复行为或其他平台的重存行为。
