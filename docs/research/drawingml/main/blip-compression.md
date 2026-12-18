# 图片压缩设置

`a14:useLocalDpi` 指定图片自身的压缩设置是否覆盖文档默认设置。Excel 在同一张工作表里写出了三种情况，分别是没有该扩展、扩展省略 `val` 和显式 `val="0"`。三张图片的填充都没有声明 `dpi`。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.13–14、§20.1.10.12、§20.1.2.2.14–15 及 Part 1、Part 4 的 `dml-main.xsd` 对 Strict 和 Transitional 的以下约束一致。

- `a:blip` 的 `cstate` 可选，取值为 `email`、`screen`、`print`、`hqprint` 或 `none`，默认值为 `none`。图片填充 `blipFill` 上的 `dpi` 是单独的可选无符号整数。
- `CT_Blip` 允许零个或多个图片效果，之后最多一个 `a:extLst`。列表中允许零个或多个 `a:ext`，每项必须有 `uri`。

[MS-ODRAWXML §2.3.3.42](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/2d5944fe-ef10-4a1e-8c47-3bcee2917930) 定义 `a14:useLocalDpi` 的 `val` 控制所在 `a:blip` 的 `cstate` 是否覆盖文档默认压缩设置。元素没有子元素。`val` 是可选的 `xsd:boolean`，可写成 `true`、`false`、`1` 或 `0`。元素存在而属性省略时，Schema 默认值为 `true`。

同一规范列出了不同的扩展 URI 写法。

- [§2.3.1.13 元素定义](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/c05c287f-f63e-4fa9-8163-e3e106b4105f) 给出 `{28A0092B-C50C-407e-A947-70E740481C1C}`。[§3.3 示例](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f10da8b6-40f3-4527-9c3d-9f5c2e9cff45) 使用相同的 GUID，省略了花括号。
- [§2.2.3 图片扩展表](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/58d882d6-5e9b-4682-95b3-2606577073eb) 为 `imgProps` 和 `useLocalDpi` 都列出 `http://schemas.microsoft.com/office/drawing/2010/main`。该地址也是两个元素的命名空间。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

1. 打开[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)，保留原有图片 `Logo`。从文件插入一张 900 × 600 像素、300 ppi 的 RGB 格纹 PNG，放置在单元格上。对象模型读到初始宽高为 216 × 144 磅。改名为 `DpiGrid`，调至 144 × 96 磅后保存。
2. 从“文件 → 缩减文件大小”打开“压缩图片”，选择“电子邮件（96 ppi）”，应用到全部图片并保存。`DpiGrid` 的 `cstate` 从 `print` 变成 `email`，原有的 `val="0"` 消失，元素保留。
3. 重新打开，插入同一份原始 PNG，命名为 `PrintGrid`，同样调至 144 × 96 磅后保存。[三张图片的对照样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/picture-compression.xlsx)保留了两种压缩声明。

按 `xl/drawings/drawing1.xml` 中的 `r:embed` 和对应关系定位 PNG。下表的像素数来自 PNG 的 `IHDR`，密度按 `pHYs` 换算后取整。

| 图片 | 关系 | `cstate` | `a14:useLocalDpi` | PNG |
| --- | --- | --- | --- | --- |
| Logo | rId2 | 省略 | 无该扩展 | 1 × 1 |
| DpiGrid | rId3 | email | 省略 `val` | 192 × 128，96 ppi |
| PrintGrid | rId4 | print | `val="0"` | 440 × 293，220 ppi |

两处扩展的 `a:ext/@uri` 均为 `{28A0092B-C50C-407E-A947-70E740481C1C}`，带花括号，字母均大写。上述密度只对应本次保存的 PNG。

### 边界输入读取与重存

分别重开并保存首次插图、压缩后、再次插图并脱敏后的三份文件。逐份比较重存前后的绘图 XML，三组共七个 `a:blip` 元素逐字节一致，包括省略 `val` 的写法。

## 未实测范围

未实测 Windows、Web 和 Strict 原生写出。未在 Excel 中重存无花括号的 URI、命名空间地址形式的 URI、显式 `true` 或非法载荷，也未改变文档默认压缩设置。
