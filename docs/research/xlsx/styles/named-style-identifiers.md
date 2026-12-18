# 命名样式的标识与扩展

同名样式可以沿用相同的 `xfId`，却具有不同的 `xr:uid`。在 Excel for Mac 样张中，修改数字格式保留了原标识，删除后同名重建则换了标识。

## 规范

- [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.8.7、§18.8.8 和 Part 1、Part 4 的 `sml.xsd` 规定，`cellStyle` 的 `xfId` 必填，引用[命名样式的格式定义](./xf-application.md#记录与引用)。Strict 与 Transitional 的 `CT_CellStyle` 均未定义 `uid`，唯一允许的标准子元素是可选的 `extLst`，至多出现一次。
- [MS-XLSX §2.5.10](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/05198417-f8f7-4ee4-9678-59599f962c90) 和 [§5.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ba37a83-255b-4e2d-ae7b-b4d14d44ad3a) 在 `http://schemas.microsoft.com/office/spreadsheetml/2014/revision` 命名空间声明 `uid`。类型为 `ST_Guid`，按 ECMA-376 Part 1 §22.9.2.4 和两版 `shared-commonSimpleTypes.xsd`，值为带花括号、按 8-4-4-4-12 分组的大写十六进制数。上述条款未规定 `cellStyle` 必须带有此属性，也未规定同名重建时如何分配标识。
- Part 1 §18.2.7、§18.2.10 说明以 `uri` 标识扩展。两版 `sml.xsd` 均允许 `extLst` 包含零到多个 `ext`。`CT_Extension` 的 `uri` 是可选的 `xsd:token`，内容为一个 `xsd:any` 子元素，按 `lax` 处理。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 分别操作[命名样式母本](../../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-local-overrides.xlsx)的三个副本。母本的 `Probe` 带有 `xr:uid="{67521E75-2041-BE45-BBEE-E33ADD7478FB}"`，内建样式“常规”省略该属性。三份副本的 `Probe` 均写出 `xfId="1"`。

| 操作 | 保存前读出的数字格式 | 重存后的 `Probe` 标识 |
| --- | --- | --- |
| 直接保存 | `0.00` | 不变 |
| 修改 `number format` | `0.00000` | 不变 |
| 删除 `Probe` 后在同一工作簿[同名重建](../../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-recreated.xlsx) | `General` | `{CE264D3C-655A-5E45-8553-458E7678BAD7}` |

脱敏后的重建样张再次保存时，`cellStyles` 片段逐字节不变，`cellXfs` 从 4 项减至 3 项。

### 边界输入读取与重存

另取同一母本的三个副本，只改 `xl/styles.xml` 中 `Probe` 的声明。三份均能打开并保存。

- 删除 `xr:uid` 后，此次重存写入 `{00000000-0005-0000-0000-000000000000}`。
- 添加空的 `<extLst/>` 后，重存时该元素消失。
- 添加 `<extLst><ext uri="urn:fixture:style"><p:flag xmlns:p="urn:fixture:style" v="1"/></ext></extLst>` 后，[重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/named-style-extension.xlsx)保留了扩展的 URI、子元素、属性和样式标识。脱敏后再次保存，`styles.xml` 逐字节不变。

## 未实测范围

Windows、Web、Strict 原生写出、跨工作簿复制、非法标识和省略扩展 URI 时的 Excel 行为均未实测。重建与删除标识的实验只记录各次输出，不推断标识生成规则。
