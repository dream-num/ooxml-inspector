# 行、列与单元格的样式索引

工作表通过 `c@s`、`row@s`（仅在 `customFormat` 为真时）与 `col@style` 引用 `cellXfs`，三者在 XSD 中默认值均为 0。Excel for Mac 在写出与重存时会省略显式 0 索引以及全为默认 0 的行/列样式声明。

## 规范

核对 ECMA-376 第四版 Part 1 正文与 Part 1、Part 4 随附的 SpreadsheetML XSD。Strict 的命名空间为 `http://purl.oclc.org/ooxml/spreadsheetml/main`，Transitional 为 `http://schemas.openxmlformats.org/spreadsheetml/2006/main`。两套 XSD 中下列三个索引都是可选的 `xsd:unsignedInt`，默认值均为 0。默认值无法说明文件是否写出了属性。

| 条款 | 属性 | 含义 |
| --- | --- | --- |
| §18.3.1.4 | `c@s` | 单元格样式索引 |
| §18.3.1.73 | `row@s` | 行样式索引。行样式的应用还取决于 `customFormat`，该可选布尔属性默认为 false |
| §18.3.1.13 | `col@style` | 列范围的默认样式索引 |

§18.8.10 和 §18.8.45 定义 `cellXfs` 及其 `xf` 记录。索引从 0 开始。完整的格式还涉及样式 XF，详见 [XF 记录](./xfs.md)。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

2026-12-16 使用 Microsoft Excel for Mac 16.115.3（build 16.115.26112915），通过 AppleScript 新建工作簿，将第一张表命名为 `Direct`。依次将 B:C 两列、第 4 行设为粗体，向 D1 写入 41 并加粗，向 E1 写入 42，向 B4 写入 43 并设为斜体，向 F1 写入 44 并设数字格式 `0.0000`。保存为 Transitional XLSX。

[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/direct-references.xlsx)已替换作者和最后修改者并移除本机路径。解包后核对工作表与样式表字节均未改变。分别用 Excel 打开脱敏样张和两个变体的独立副本，读取值、粗体、斜体和数字格式，再原位保存并关闭。

| 位置 | 原生 XML | 脱敏副本打开后的对象模型读数 |
| --- | --- | --- |
| B:C、第 4 行、D1 | 一条 `col` 覆盖 2 至 3 列，`style="1"`。第 4 行有 `s="1" customFormat="1"`，D1 有 `s="1"` | D1 为数值 41，粗体、非斜体 |
| B4 | `s="2"`，对应字体含 `b` 和 `i` | 数值 43，粗体、斜体 |
| E1 | 有 `c`，省略 `s` | 数值 42，非粗体、非斜体 |
| F1 | `s="3"`，对应 `numFmtId="176"` | 数值 44，格式 `0.0000` |
| B2、E4、C4 | 均无 `c` | 均返回空字符串，粗体、非斜体 |

四个数值的 AppleScript 类型均为 `real`，空字符串为 `text`。除 F1 外，所查单元格的数字格式均为 `General`。脱敏副本重存后的 `xl/worksheets/sheet1.xml` 和 `xl/styles.xml` 与重存前逐字节相同。

### 显式零索引对照

两个变体分别以脱敏样张为起点，仅修改 `xl/worksheets/sheet1.xml`。

- **单元格**。给 E1 添加 `s="0"`。七个位置的读数均与原样张相同。重存后 E1 省略 `s`，工作表和样式表与原样张逐字节相同。
- **行和列**。同时将第 4 行的 `s` 和 B:C 的 `style` 从 1 改为 0，保留 `customFormat="1"`。B2、E4、C4 均变为非粗体，其余读数不变。重存后工作表省略整个 `cols`，第 4 行仍包含 B4，但省略 `s` 和 `customFormat`。D1 与 B4 仍分别引用 XF 1 和 2。

## 未实测范围

本轮仅在 Mac Excel 上使用 Transitional 工作簿。Windows、Web、Strict 原生写出、行列样式冲突的优先级和损坏引用修复均未实测。界面弹窗未单独监测。
