# 图表系列的负值填充

XlsxWriter 3.2.9 可以同时写出 `c:invertIfNegative` 和 `c14:invertSolidFillFmt`。仅凭开关无法判断文件是否声明了负值颜色。

## 规范

[MS-ODRAWXML §2.2.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1412a3ef-0c28-46f3-aa69-5d80813e059f) 为条形、柱形和气泡系列的负值填充分配扩展 URI `{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}`。[§2.7.3.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/4f9e1727-6e5f-4356-a825-cc824f01c8fb) 的 `CT_InvertSolidFillFmt` 在 XSD 中要求恰一个 `c14:spPr`，正文另要求该形状属性须有 `a:solidFill`。MS-ODRAWXML §5.10 的 XSD 将 `c14` 绑定到 `http://schemas.microsoft.com/office/drawing/2007/8/2/chart`，导入的 `a` 为 `http://schemas.openxmlformats.org/drawingml/2006/main`。

正文限定宿主为 `barChart`、`bar3DChart` 或 `bubbleChart`。系列有常规形状属性时须声明实色填充。正文还禁止与系列的 `invertIfNegative` 同时出现，以下两个样张与这一条不符。

## XlsxWriter 3.2.9 写出

在 macOS 27.2.1 上使用 Python 3.9.6 写出三份工作簿。在工作表 `Sales` 的 A1、A2 分别写入 10、−4，插入单系列柱形图。常规填充设为 `#336699`，启用 `invert_if_negative`，仅改变 `invert_if_negative_color`。解包检查 `xl/charts/chart1.xml`。

```python
import xlsxwriter
from datetime import datetime
for name, color in [('red', '#CC2233'), ('orange', '#FF9900'), ('omitted', None)]:
    with xlsxwriter.Workbook(name + '.xlsx') as w:
        w.set_properties({'created': datetime(2025, 1, 1)})
        sheet = w.add_worksheet('Sales')
        sheet.write_column('A1', [10, -4])
        chart = w.add_chart({'type': 'column'})
        chart.add_series({
            'values': '=Sales!$A$1:$A$2',
            'fill': {'color': '#336699'},
            'invert_if_negative': True,
            'invert_if_negative_color': color,
        })
        sheet.insert_chart('C1',chart)
```

| 参数 | 系列开关 | 扩展内的实色填充 |
| --- | --- | --- |
| `#CC2233` | `val="1"` | `a:srgbClr val="CC2233"` |
| `#FF9900` | `val="1"` | `a:srgbClr val="FF9900"` |
| `None` | `val="1"` | 未写出该扩展 |

三个系列的常规填充均为 `336699`，数值引用均为 `Sales!$A$1:$A$2`，缓存依次为 `10`、`-4`。

## 未实测范围

Office 测试副本打开超时，复查时无法访问 Excel 窗口。未实测 Excel 或 PowerPoint 的原生写出、重存和渲染。未用上述生成器验证三维条形图、气泡图或 Strict 文件。
