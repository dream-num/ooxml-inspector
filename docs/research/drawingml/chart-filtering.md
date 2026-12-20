# 图表筛选声明

系列标题、分类标题和它们内部的公式引用可以共用同一个扩展 URI。只有查看宿主位置和子元素才能区分这些信息。

## 规范

[MS-ODRAWXML §2.2.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e3f5da8f-107c-4c85-bdb2-f93dfdae4ec3) 为筛选扩展分配 URI `{02D57815-91ED-43cb-92C2-25804820EDAC}`。§5.13 的 XSD 将 `c15` 绑定到 `http://schemas.microsoft.com/office/drawing/2012/chart`，导入的 `c` 为 `http://schemas.openxmlformats.org/drawingml/2006/chart`。

- §2.6.1.6、§2.6.3.6 的 `filteredBarSeries` 位于 `barChart` 或 `bar3DChart` 的扩展列表内，必须有一个 `c15:ser`，类型为 `c:CT_BarSer`。系列的索引、顺序、标题与数据源等子元素仍用 `c` 命名空间。
- [§2.6.3.13](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/7dde8bd5-95e3-43b1-82c8-2fb74b331257) 的 `filteredSeriesTitle` 须有一个 `c15:tx`，类型为 `c:CT_SerTx`，二选一声明 `c:v` 或 `c:strRef`。
- §2.6.3.8 的 `filteredCategoryTitle` 须有一个 `c15:cat`，类型为 `c:CT_AxDataSource`，允许一个字符串或数字的字面量、引用或多级字符串引用。
- §2.6.3.15 的 `formulaRef` 须有一个 `c15:sqref`，XSD 类型为字符串，正文另对引用语法作了限制。该扩展出现在 `c:strRef`、`c:numRef` 或 `c:multiLvlStrRef` 的 `c:extLst` 下。
- [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 4 的 `dml-chart.xsd` 对这三种普通引用均要求先有 `c:f`，然后依次允许缓存与扩展列表各一次。问题报告 #271 记录了 Excel for Mac 16.115.3 删除源表后保存的筛选标题。按报告中的简化样例，以下构造输入省略普通公式，并将缓存放在扩展列表之后，用于检查兼容读取。

## 构造对照

在 macOS 27.2.1 上用 Python 3.9.6 和 XlsxWriter 3.2.9 生成单系列柱形图。工作表名为 `Report`，A1、A2 依次写入 10、20，系列仅设置 `values='=Report!$A$1:$A$2'`。保留原文件，另在副本的 `xl/charts/chart1.xml` 中给唯一的系列末尾插入以下片段，`c` 继承图表根声明。

```xml
<c:extLst xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">
  <c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}">
    <c15:filteredSeriesTitle><c15:tx><c:strRef>
      <c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}">
        <c15:formulaRef><c15:sqref>#REF!</c15:sqref></c15:formulaRef>
      </c:ext></c:extLst>
      <c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>#REF!</c:v></c:pt></c:strCache>
    </c:strRef></c15:tx></c15:filteredSeriesTitle>
  </c:ext>
  <c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}">
    <c15:filteredCategoryTitle><c15:cat><c:strRef>
      <c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}">
        <c15:formulaRef><c15:sqref>#REF!</c15:sqref></c15:formulaRef>
      </c:ext></c:extLst>
    </c:strRef></c15:cat></c15:filteredCategoryTitle>
  </c:ext>
</c:extLst>
```

两份文件均只有一个普通系列，无普通标题和分类，数值公式为 `Report!$A$1:$A$2`。副本的两个筛选标题依次保留 `#REF!`，仅系列标题有第 0 点缓存。另将图表改为折线图，去除条形方向、改用标准分组并仅保留无缓存的系列标题，验证带工作表名的 `Data!#REF!`。

## 整条筛选系列的构造对照

在相同环境下生成簇状柱形图。工作表 `Report` 的 A1:C1 分别为 Amount、Budget、Forecast。三列的第 2、3 行依次为 10 和 20、30 和 40、50 和 60。各系列的标题和数值均引用对应的单元格。

从 `c:barChart` 中移除第 3 条系列，保留前两条作为对照。在两个副本中，将移出的系列放进轴 ID 之后的 `c:extLst/c:ext/c15:filteredBarSeries`，使用上文的筛选 URI。仅将系列根改名为 `c15:ser`，保留 `c:idx` 和 `c:order` 的值 2。

- 第一份保留原来的 `c:f`。标题和数值的公式分别是 `Report!$C$1` 和 `Report!$C$2:$C$3`。
- 问题报告 #252 记录了 Excel for Mac 16.115.3 重存后出现扩展引用，未注明缓存顺序。第二份构造输入分别将两个 `c:f` 换成上文的 `c:extLst/c:ext/c15:formulaRef/c15:sqref`，本次将扩展放在原有缓存之前。引用文字不变。

解包核对两个副本，标题缓存为 Forecast，数值缓存索引 0、1 依次对应 50、60。三份文件的普通系列索引均为 0、1。

## 未实测范围

Office 测试副本打开超时，无法访问 Excel 窗口。以上扩展均由 Python 脚本改写 XML 生成的合成输入，未实测 Office 原生写出、重存、筛选行为或显示效果。
