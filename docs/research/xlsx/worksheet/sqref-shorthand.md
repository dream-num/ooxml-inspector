# 工作表区域列表的整行与整列简写

Excel for Mac 读取保护区域、标准数据验证和忽略错误的 `sqref` 时接受整行与整列简写。重存时补齐网格边界，保护区域中的其他区域仍保留。

## 规范

[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.3.1.71、§18.3.1.51、§18.3.1.32 分别规定 [protectedRange、ignoredError](extra-blocks.md) 与 [dataValidation](hyperlinks-dv-tables.md) 的声明。三者均要求 `sqref`。Strict 与 Transitional 的 `sml.xsd` 均将 `ST_Sqref` 定义为 `ST_Ref` 列表。§18.18.62 的正文未明确端点写法，XSD 的字符串类型未限制此类简写。[MS-OI29500 §2.1.1090](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/fe7f7a7d-5ec7-41f8-8631-3ac7884f0883) 要求单格或由两个单元格端点构成的区域，Excel 实际读取范围更宽。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 边界输入读取与重存

用 XlsxWriter 3.2.9 创建一个 Transitional 工作簿，依表中顺序为每个输入新建一张空工作表，调用一次对应方法（`ref` 为输入字符串）。打开独立副本，无修复提示。保存并关闭后逐表比较工作表 XML。

| 元素与生成方法 | 输入 | 重存 sqref | 其他声明 |
| --- | --- | --- | --- |
| protectedRange，`unprotect_range(ref, 'InputArea')` | `B:B`、`3:5`、`A1 B:B` | `B1:B1048576`、`A3:XFD5`、`A1 B1:B1048576` | 均保留名称 InputArea |
| dataValidation，`data_validation('A1', {'validate':'integer', 'criteria':'>', 'value':0, 'multi_range':ref})` | `B:B`、`3:5` | `B1:B1048576`、`A3:XFD5` | 保留 whole、greaterThan 和 formula1 文本 0，新增 xr:uid |
| ignoredError，`ignore_errors({'number_stored_as_text':ref})` | `B:B`、`3:5` | `B1:B1048576`、`A3:XFD5` | 均保留 numberStoredAsText="1" |

保存前通过 AppleScript 读取各单元格的 `validation.formula1`。整列规则在 B1、B2、B1048576 返回 0，在 A1、C2 返回 missing value。整行规则在 A3、XFD5 返回 0，在 B2、A6 返回 missing value。

## 未实测范围

Windows、网页版、Strict 写出、x14 扩展简写、越界与倒序输入、实际编辑权限和错误提示界面均未实测。
