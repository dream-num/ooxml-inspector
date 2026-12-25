# 图表系列线

PowerPoint for Mac 重存复合饼图时保留了系列线的线宽和颜色。省略系列线的对照组重存后仍无此项声明。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.16、§21.2.2.126、§21.2.2.176 和 Part 1、Part 4 的 `dml-chart.xsd` 规定，以下两个图表组允许声明零到多条 `c:serLines`。

- `c:barChart` 中位于 `c:overlap` 之后、`c:axId` 之前。
- `c:ofPieChart` 中位于 `c:secondPieSize` 之后、`c:extLst` 之前。

每条声明使用 `CT_ChartLines`，仅有一个可省略的 `c:spPr`。它与数据标签下的引导线分别声明。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 边界输入读取与重存

将[图表关系实验](../pptx/chart-relationships.md#边界输入读取与重存)中关系地址为 `2012` 的饼图改成 `c:ofPieChart`。设 `ofPieType` 为 `pie`，系列的 `numLit` 改为 1、2、3、4 四个点，`splitType` 为 `pos`，`splitPos` 为 1。在一份副本的 `c:splitPos` 后加入以下声明，另一份省略。

```xml
<c:serLines>
  <c:spPr>
    <a:ln w="12700"><a:solidFill><a:srgbClr val="1255AA"/></a:solidFill></a:ln>
  </c:spPr>
</c:serLines>
```

两份均能打开和重存。前者保留线宽 `12700` 和颜色 `1255AA`，后者仍未写出 `c:serLines`。

## 未实测范围

在上述声明后追加同宽、颜色为 `AA5512` 的第二条声明，12 秒内未确认打开。随后仅写 `<c:serLines/>` 的副本在 16 秒内也未确认打开。两次超时原因未确认，无法判断重存行为。未实测二维柱形图、Strict 或其他平台的重存，也未验证显示效果。
