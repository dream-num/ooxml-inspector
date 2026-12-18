# 工作簿文件共享设置

`xl/workbook.xml` 的 `fileSharing` 分别记录只读建议和修改密码的验证信息。Mac Excel 通过 AppleScript 设置 `write password` 后普通保存，样张只写出用户名，重开时 `write reserved` 为假。用“另存为”指定修改密码后，文件写出完整的验证属性，重开时该标志为真。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.2.27 和附录 A.2 的 `CT_Workbook` 允许在 `fileVersion` 之后、`workbookPr` 之前出现至多一个 `fileSharing`。Strict 与 Transitional 分别使用 `http://purl.oclc.org/ooxml/spreadsheetml/main` 和 `http://schemas.openxmlformats.org/spreadsheetml/2006/main` 命名空间。

Part 1 §18.2.12 和两套 XSD 的 `CT_FileSharing` 定义了以下声明。该元素无子元素，属性在 XSD 中均可省略。

| 属性 | 类型和含义 |
| --- | --- |
| `readOnlyRecommended` | 布尔值，默认假。表示打开文件时是否建议用户以只读方式打开 |
| `userName`、`algorithmName` | `ST_Xstring`（§22.9.2.19），分别记录保留写权限的用户名与算法名 |
| `hashValue`、`saltValue` | 修改密码的哈希值和盐，使用 [XML Schema §3.2.16 的 base64Binary](https://www.w3.org/TR/xmlschema-2/#base64Binary)，允许 XML 空白 |
| `spinCount` | 迭代次数，类型为 `unsignedInt` |
| `reservationPassword` | 仅 Transitional。Part 4 §15.2.1、§15.7.2 定义的旧式验证值，类型为 `ST_UnsignedShortHex`，用四位十六进制表示两个字节 |

**正文与 XSD 的约束范围不同。** §18.2.12 描述修改密码时要求在省略 `hashValue` 的情况下由 `reservationPassword` 保存旧式验证值。Strict 未定义后者。两套 XSD 均未要求每个元素都含密码验证值，下面的只读建议样张也未写出任一种值。

[MS-OI29500 §2.1.573](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2faf54e7-9805-4ca5-a4e7-e74f85d96201) 记载 Office 要求出现 `reservationPassword` 时提供 `userName`，用户名出现时长度须为 1 到 54 个字符。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

每次从 [defined-names.xlsx](../../../packages/xlsx/tests/fixtures/excel-native/workbook/defined-names.xlsx) 的独立副本开始。用 AppleScript 分别设置只读建议、直接设置修改密码或通过“另存为”指定修改密码。测试密码为 `fixture`。样张中的用户名已替换为 `fixture`。

| 操作 | 保存后读取的对象属性 | 写入的文件共享设置 |
| --- | --- | --- |
| [开启只读建议](../../../packages/xlsx/tests/fixtures/excel-native/workbook/file-sharing-recommended.xlsx)后保存 | `read only recommended` 为真 | 仅 `readOnlyRecommended="1"` |
| 显式设为假，或先设真再取消后保存 | `read only recommended` 为假 | 省略整个元素 |
| 设置 [write password 属性](../../../packages/xlsx/tests/fixtures/excel-native/workbook/file-sharing-user.xlsx)后普通保存 | `write reserved` 为真 | 仅 `userName` |
| [另存为](../../../packages/xlsx/tests/fixtures/excel-native/workbook/file-sharing-reserved.xlsx)时设置 `write reservation password` | `write reserved` 为真 | `userName`、`algorithmName="SHA-512"`、`spinCount="100000"`、`hashValue` 和 `saltValue`，后两项解码后分别为 64 和 16 字节 |

### 边界输入读取与重存

用 `open workbook` 重新打开三份脱敏样张的副本，指定测试用修改密码并设置 `ignore read only recommended` 为真。三次的 `read only` 均为假。

- 只读建议样张的 `read only recommended` 仍为真，重存保留该属性。另一次重开后取消建议再保存，整个元素消失。
- 仅有用户名的样张重开时 `write reserved` 为假，重存后整个元素消失。同时设置只读建议和 `write password` 后普通保存的对照件，重存后只留下只读建议。
- 通过“另存为”指定修改密码的样张重开时 `write reserved` 为真，重存保留全部五个属性及其值。再开启只读建议，重开后两个标志均为真，重存保留全部六个属性。

用 openpyxl 3.1.3 分别读取并另存三份入库样张，三个输出均省略 `fileSharing`。

## 未实测范围

未实测 Windows、Web、Strict 原生写出、旧式验证值、用户名长度边界、未提供或提供错误修改密码时的行为。两种保存方式的差异仅在上述 Mac Excel 版本与 AppleScript 调用中观察到。
