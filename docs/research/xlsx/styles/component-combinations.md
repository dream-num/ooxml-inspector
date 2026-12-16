# Excel 如何保存和读取行列交点的样式组件

**编辑和打开文件要分开观察。** 在 Excel 里先后设置整列、整行和单元格时，交点的一个 [XF](./xfs.md) 可以同时引用列操作产生的字体、行操作产生的填充和单元格操作产生的边框。打开已有文件时，即使删除该 XF 的字体引用，实测也没有从列里补回字体。

[规范核对](./coordinate-spec.md)列出了 ECMA-376 Part 1 §18.3.1.4、§18.3.1.13、§18.3.1.73、§18.8.10 和 §18.8.45 的适用范围。以下结果来自具体版本的导入、编辑和保存实验。

## 从开源实现提出的对照问题

从 Excel 原生文件 `CRX.xlsx` 派生 `paths.xlsx`。保留 B:E 列的蓝色粗体和 `0.00`。第 3 行无样式，第 4 行启用黄色填充的 XF 3，第 5 行同样引用 XF 3 但设 `customFormat="0"`。每行 B 列没有 `c`，C 列有值 12 且省略 `s`，D 列有值 12 且显式 `s="0"`，E 列只有空记录 `<c r="…"/>`。

另外两份文件各改一个条件。`sparse-row` 从行 XF 删除值为 0 的 `fontId`、`numFmtId` 和 `borderId`。`overlap` 在原列记录之后添加覆盖 B:C 的黄色 XF 3。三份共 36 个坐标，均由 Excel 打开后直接读取。

| 代码路径与可验证的预测 | 同一文件的库实测 | Excel for Mac 实测 |
| --- | --- | --- |
| LibreOffice Calc 26.2.4.2 [导入缺少 s 的单元格](https://github.com/LibreOffice/core/blob/0229ac93fcf0d7cbc6376066c6f35021cef002dc/sc/source/filter/oox/sheetdatacontext.cxx#L347)得到 -1，[跳过负索引](https://github.com/LibreOffice/core/blob/0229ac93fcf0d7cbc6376066c6f35021cef002dc/sc/source/filter/oox/sheetdatabuffer.cxx#L716-L722)，[按行列范围补空缺](https://github.com/LibreOffice/core/blob/0229ac93fcf0d7cbc6376066c6f35021cef002dc/sc/source/filter/oox/sheetdatabuffer.cxx#L374-L455)。省略 s 与显式零应有差异。 | UNO 读到 C3 粗体及 `0.00`，C4、E4 黄底，D4 默认。 | C3、C4、E4、D4 全是默认。只有缺少记录的 B3、B5 取列，B4 取行。 |
| Calc [处理交叠的列范围](https://github.com/LibreOffice/core/blob/0229ac93fcf0d7cbc6376066c6f35021cef002dc/sc/source/filter/oox/worksheethelper.cxx#L749-L828)时避开已占用范围。 | `overlap` 的 B3 保留第一条的粗体及 `0.00`。 | B3 是后一条的黄底及 General，与[交换顺序实验](./coordinate-boundaries.md)一致。 |
| Apache POI 5.4.1 [XSSFCell.getCellStyle](https://github.com/apache/poi/blob/REL_5_4_1/poi-ooxml/src/main/java/org/apache/poi/xssf/usermodel/XSSFCell.java#L560-L586) 在没有显式索引时查列。 | C4、E4 粗体及 `0.00`，D4 默认。普通 getCell 取不到 B4。 | C4、E4 与 D4 相同，B4 黄底。 |
| ExcelJS 4.4.0 [新建 Cell 时逐项合并行列](https://github.com/exceljs/exceljs/blob/v4.4.0/lib/doc/cell.js#L99-L119)，[装载已有模型时替换样式](https://github.com/exceljs/exceljs/blob/v4.4.0/lib/doc/cell.js#L339-L355)。[行解析](https://github.com/exceljs/exceljs/blob/v4.4.0/lib/xlsx/xform/sheet/row-xform.js#L76-L86)读取 s。 | getCell 取 `paths` 的 B4 得到黄底及 `0.00`，C4 没有这两项。换成 `sparse-row` 后 B4 还出现粗体。B5 也出现黄底。 | 两份文件 B4 都只有黄底，常规字重及 General。B5 都是列样式。 |
| [openpyxl 3.1.3 源码包](https://pypi.org/project/openpyxl/3.1.3/#files)中 worksheet/_reader.py 的 parse_cell 将缺失 s 读为 0，bind_cells 按索引绑定。worksheet/worksheet.py 的 _get_cell 为缺失坐标新建 Cell。 | 普通模式读取 C4、D4 都是常规字重、无填充、General。B3、B4 也如此。 | C4、D4 相符。B3 和 B4 分别有列和行的格式。 |

这里的默认指本组 XF 0 对应的黑色常规字重、无填充和 General。各库 API 的表格只记录列出的属性。查询时创建对象与打开原文件时已经存在单元格是两种不同条件。

## 在 Excel 中交换编辑顺序

先写入 B4 = 12、E4 = 34、G1 = 56，依次执行文件名中的三个操作，最后写入 C4 = 0.5，D4 始终不写值。

- C 为 B:E 整列设置蓝色粗体和 `0.00`。
- R 为第 4 行设置黄色实心填充。
- X 为 B4 设置红色中等粗细下边框、水平居中、自动换行和解锁。为 C4 设置红色常规字重、绿色填充和 `0%`。

六份文件的 B4 都有独立的 `c@s`，对应 XF 同时包含上述六类格式。D4 即使没有值，也写出了与 E4 相同的样式索引。两者都有蓝色粗体、黄底和 `0.00`。C4 有冲突的属性随最后一次修改该属性的操作变化。

| 文件名 | C4 字体 | C4 填充 | C4 数字格式 |
| --- | --- | --- | --- |
| CRX、RCX | 红色常规 | 绿色 | `0%` |
| CXR | 红色常规 | 黄色 | `0%` |
| RXC | 蓝色粗体 | 绿色 | `0.00` |
| XCR、XRC | 蓝色粗体 | 黄色 | `0.00` |

## 修改 CRX 的已有记录再打开

| 文件名 | 对输入文件的改动 | Excel 读数 |
| --- | --- | --- |
| missing、row-off | 删除 D4 记录，后者还关闭行 customFormat | 前者只有黄底，后者只有蓝色粗体及 `0.00`。 |
| empty、zero | D4 留空记录，分别省略 s 和写 0 | 两者都恢复默认。 |
| border、partial | B4 只保留下边框，字体、填充和数字格式索引分别写 0 或省略 | 两者都只有红色中等粗细下边框。 |
| no-font | 删除 B4 对应 XF 的 fontId、applyFont | 保留黄底，字体变为黑色常规。 |
| no-fill | 删除 B4 对应 XF 的 fillId、applyFill | 保留蓝色粗体，失去黄底。 |

## 复核口径

2026-12-16 用 Microsoft Excel for Mac 16.115.3（build 16.115.26112915）打开 [18 份样张](../../../../packages/xlsx/tests/fixtures/style-components/)，通过 AppleScript 在重存前采集 [143 条读数](../../../../packages/xlsx/tests/fixtures/style-components/readings.tsv)。六份编辑顺序样张和八份修改件各读 G1、B2、A4、B4:E4。另有三份行列对照及一份 Excel 原生报表。报表包括深蓝底白色粗体表头、日期、负数标红带括号、解锁的百分比、双下边框合计和带删除线的斜体。

读数中 case 对应文件名，value 和 type 仅作定位。颜色为六位 RGB，无填充时另看 solid。bottom 表示有下边框，mediumOrDouble 在报表中检查双线，其余文件检查中等粗细。size、italic、strike 仅在报表测量。缺测、空值或不适用记为 `-`。报表两条自定义格式比较时去掉 XML 格式代码中转义连字符和括号的反斜线。

沿用[坐标选择顺序](./coordinate-boundaries.md)，每个位置只取一个 XF。本组缺少组件索引时以组件 0 对照。原件和 Excel 重存副本各 143 个位置的所测样式属性均与打开时读数一致。未实测 Windows 版、条件格式、表格样式叠加或命名样式继承，未比较屏幕渲染。
