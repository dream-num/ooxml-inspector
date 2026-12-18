# 工作簿属性扩展与兼容版本

同一份工作簿可以同时声明标准、x14 和 x15 三种 `workbookPr`。Excel 重存时写出的 `defaultImageDpi` 包括 330 和 32767，超出 MS-XLSX 正文列出的三个值，符合 XSD 的 `unsignedInt` 类型。兼容版本在另一条扩展中单独声明。

## 规范

[MS-XLSX §2.2.4.11](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e29966e2-5baa-4fcf-84c9-082025e1be13) 列出 `workbook/extLst/ext` 的 URI 和对应载荷。以下三个扩展各含一个指定元素，均无子元素。Strict 与 Transitional 的[工作簿主命名空间](workbook.md)不同，扩展使用各自固定的命名空间。

| 扩展 URI | 元素 | 命名空间 |
| --- | --- | --- |
| `{79F54976-1DA5-4618-B147-4CDE4B953A38}` | `x14:workbookPr` | `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main` |
| `{140A7094-0E35-4892-8432-C4D2E57EDEB5}` | `x15:workbookPr` | `http://schemas.microsoft.com/office/spreadsheetml/2010/11/main` |
| `{D14903EA-33C4-47F7-8F05-3474C54BE107}` | `xlwcv:version` | `http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion` |

以下属性均可省略。

- [x14 工作簿属性 §2.6.10](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/00f1eb63-1e0c-423f-96d6-f139202df390)的 `defaultImageDpi` 在 XSD 中为无符号整数，默认 220。正文限于 96、150、220 DPI，其用途还取决于图片压缩和局部分辨率设置。`discardImageEditData` 为布尔值，默认假。`accuracyVersion` 为无符号整数，默认 0，正文建议取 0。
- [x15 工作簿属性 §2.6.117](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3a493a30-7710-496c-a395-9d9e9ea71b8a)的 `chartTrackingRefBase` 为布尔值。真表示图表数据点属性和标签跟随引用，假表示跟随图表中的位置，默认假。
- [兼容版本 §2.6.259](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/294f537a-8085-415a-82ad-979e2912c316)与 [§5.42 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/a5954858-15b3-4cde-98b3-670ea2710489)将 `setVersion` 和 `warnBelowVersion` 定义为无符号整数。前者无默认值，后者默认 0。正文要求前者不小于后者。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[原生切片器样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-pivot.xlsx)在 Sales 表上有两个切片器。解包查看 `xl/workbook.xml`，根级 `workbookPr` 有 `codeName` 和 `defaultThemeVersion`。切片器缓存引用之后依次出现空的 `x14:workbookPr`、带 `chartTrackingRefBase="1"` 的 `x15:workbookPr`、计算特性和 `setVersion="2"` 的兼容版本声明。重存独立副本后，这三条属性和版本扩展不变。

### 边界输入读取与重存

每次从原生文件复制一份，只改表中一项，用 Excel 打开并保存。下表只列出目标扩展的变化。

| 合成输入 | 重存结果 |
| --- | --- |
| x14 增加 `defaultImageDpi="150"` | 保留 150 |
| x14 增加 `discardImageEditData="1"` | 保留 1 |
| x14 增加 `accuracyVersion="1"` | 保留 1 |
| x15 改为 `chartTrackingRefBase="0"` | 整条 x15 工作簿属性扩展消失 |
| 改为 `setVersion="1"` | 整条兼容版本扩展消失 |
| 保留 `setVersion="2"`，分别增加 `warnBelowVersion="0"` 和 `"1"` | 两份都只保留 `setVersion="2"` |

[组合重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/workbook-properties.xlsx)同时设置表中前三项。重存保留三项声明，脱敏后再次重存，三条扩展的属性读数不变。

### 默认图像分辨率

分别复制[切片器样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-pivot.xlsx)和[含图片的绘图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)。前者已有空的 `x14:workbookPr`，后者先添加同一扩展。每份副本只改变 `defaultImageDpi`，用 Excel 打开并保存后检查 `xl/workbook.xml`。两组的属性读数一致。

| 输入 | 重存后的 `defaultImageDpi` |
| --- | --- |
| 省略、200 或 220 | 省略 |
| 96 | [32767](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/default-image-dpi-32767.xlsx) |
| 150 | 150 |
| 300 | [330](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/default-image-dpi-330.xlsx) |
| 330 | 330 |

将 96 和 330 两组的输出再次重存，32767 和 330 均保持不变。仅对切片器样张另测了 0、331 和 600，三者重存后均为 32767。

[Microsoft Support 的 Excel 压缩图片示例](https://support.microsoft.com/en-us/excel/reduce-the-file-size-of-your-excel-spreadsheets)列出 HD（330 ppi）。在未修改 XML 的绘图样张副本上选择该选项并保存，文件中仍未声明 `defaultImageDpi`。这次操作无法确定界面选项与该属性的对应关系。

## 未实测范围

未实测 Windows、网页版、原生 Strict 写出、非法属性的修复、图像压缩结果、图表编辑行为及版本对函数计算的影响。
