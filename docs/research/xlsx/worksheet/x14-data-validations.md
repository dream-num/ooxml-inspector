# 工作表扩展中的数据验证

跨表引用的数据验证由 Excel 写入工作表根级 `extLst/ext`（URI `{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}`）下的 `x14:dataValidations`。重存时会修正容器 `count`、省略默认布尔属性并清除 `xm:sqref` 的跟踪属性；以 `x12ac:list` 替代 `x14:formula1` 的规则会被移回标准 `dataValidations` 且丢失列表内容。四个提示和错误文本属性的实测上限均为 255 个 UTF-16 代码单元，256 时 Excel 提示恢复。

`xm:sqref` 可单独写 `#REF!`。Excel 无提示打开并在重存时移除该规则，与单元格引用混写则提示恢复。整数验证仅有第二个公式时，Excel 可正常打开并在重存后保留其位置。

## 规范

[MS-XLSX §2.2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627) 将工作表根级 `extLst/ext` 的 URI `{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}` 分配给 `x14:dataValidations`。标准节点的证据见 [工作表数据验证](hyperlinks-dv-tables.md)。

| 前缀示例 | 命名空间 |
| --- | --- |
| x14 | `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main` |
| xm | `http://schemas.microsoft.com/office/excel/2006/main` |
| xr | `http://schemas.microsoft.com/office/spreadsheetml/2014/revision` |

- [§2.6.3 CT_DataValidations](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4ec60c5e-de69-4d16-944d-7fab3e45fdff) 要求 1 至 65,534 条规则。`count`、`xWindow`、`yWindow` 是可选无符号整数，`disablePrompts` 默认为假。
- [§2.6.5 CT_DataValidation](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/89029dfc-1ca8-4ff9-afe0-46f9454d09c6) 的序列依次为可选的 `x14:formula1`、`x14:formula2` 和必需的 [xm:sqref](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4d7cc415-6c51-4c71-8dbd-a2e28bdd9193)。类型和运算符决定公式的适用条件。`type`、`errorStyle`、`imeMode`、`operator` 的默认值分别为 `none`、`stop`、`noControl`、`between`。四个布尔属性默认为假。可选的 `xr:uid` 是 GUID。
- [§2.6.4 CT_DataValidationFormula](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/20ed0abd-113f-4b8a-8de3-c68e733a300a) 要求每个公式容器有一个 [xm:f](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/8e937c5e-8b74-4f10-bdf8-1d75faf211b9)，类型为 `ST_Formula`。
- [§2.6.147 CT_Sqref](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/cb63a590-70ec-4573-9e14-4197ffd2f991) 定义 `edited`、`split`、`adjusted`、`adjust` 四个可选布尔属性。`adjusted` 为真时要求 `adjust` 为真。
- §2.6.5 将 `errorTitle` 和 `promptTitle` 限为各 32 个字符，`error` 和 `prompt` 分别限为 225 和 255 个字符。同节 XSD 将四个属性都声明为可选的 `ST_Xstring`。[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §22.9.2.19 及两版 `shared-commonSimpleTypes.xsd` 中的 `ST_Xstring` 基于 `xsd:string`，没有长度上限。

### 目标引用

[MS-XLSX §2.7.1 ST_Ref](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c326af1b-1d06-4221-9584-aaadc9c94308) 允许单格、两个单元格端点组成的区域或 `ref-constant`。[§2.7.2 ST_Sqref](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/ea3aabce-53f3-40d4-9682-e4dda73cba75) 明确规定，出现 `#REF!` 时它必须是列表中唯一的值。[§5.1 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b0ddba06-ac73-4d3d-a913-8fbe4a56cf28) 中 `CT_Sqref` 扩展同一 `xm` 命名空间的 `ST_Sqref`，其列表项 `ST_Ref` 基于 `xsd:string`，未编码上述独占约束。标准数据验证的 `sqref` 属性使用 [SpreadsheetML 的同名类型](sqref-shorthand.md)。

### 公式与列表的声明

§2.6.5 规定 `none` 禁止公式。对于整数、小数、日期、时间和文本长度，`between` 和 `notBetween` 要求两个公式，其他运算符只要求第一个公式。

`custom` 和 `list` 不使用第二个公式。§2.6.5 正文在描述 `formula1` 时也列出 [§2.4.66 list](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/de43f3b8-5c1b-4e5c-96a7-7f18e7bcdb6c) 作为替代项，但同节 XSD 没有列出这个子元素，且正文另有一条要求 `custom` 必须有 `formula1`。§2.4.66 明确提到 `custom` 和 `list`，限定在列表项需加引号时使用。

## Excel for Mac 16.118.1（16.118.26121929，简体中文）公式实测

### 公式个数与类型、运算符的组合

打开[跨表验证样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cross-sheet-validation.xlsx)的独立副本。原生文件在 `Entry` 的 B2:B4 以另一张表的 A1:A3 为序列，在 C2:C4 以该表的 B1、B2 为整数上下界（见[原生写出](#原生写出)）。每次只改 `xl/worksheets/sheet2.xml` 中一条规则的一个元素或属性。六个副本均未出现修复提示。下表记录 `Entry` 首个目标单元格的验证类型、两个公式的对象模型读数及重存结果。

| 修改 | 读数 | 重存 XML |
| --- | --- | --- |
| C2:C4 删除 `formula1` | 整数，第一项空，第二项引用 `'Source Data'!$B$2` | 仅保留 `formula2`，引用不变 |
| C2:C4 删除 `formula2` | 整数，第一项引用 `'Source Data'!$B$1`，第二项空 | 仅保留 `formula1`，引用不变 |
| C2:C4 增加 `operator="equal"` | 整数，仍分别引用 B1、B2 | 保留 `equal` 和两个公式 |
| B2:B4 删除 `formula1` | 序列，两项均空 | 移至标准 `dataValidations`，无公式 |
| B2:B4 增加值为 `1` 的 `formula2` | 序列，第一项仍引用 A1:A3，第二项空 | 扩展中保留两个公式，第二项仍为 `1` |
| B2:B4 将 `type` 改为 `none` | 仅输入提示，第一项仍引用 A1:A3，第二项空 | 省略 `type`，保留 `formula1` |

§2.6.5 的 XSD 依次允许零或一个 `formula1`、零或一个 `formula2`。上述组合均符合该序列，与同节正文按类型和运算符要求的公式个数有差异。其余类型和运算符组合未实测，本组仅改变原生序列和整数规则。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在 [样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cross-sheet-validation.xlsx) 的 `Source Data` 表 A1:A3 写入 Red、Blue、Gold，B1:B2 写入 1、10。通过 Excel 对象模型为 `Entry` 表添加三条验证，保存后检查 `xl/worksheets/sheet2.xml`。

| 区域 | Excel 中的设置 | 写出结果 |
| --- | --- | --- |
| A2:A4 | 序列 Yes,No | 标准 `dataValidations` 中唯一的规则，`sqref` 为属性 |
| B2:B4 | 序列取自另一表 A1:A3 | 扩展内 `type="list"`，`formula1` 下的 `xm:f` 为 `'Source Data'!$A$1:$A$3` |
| C2:C4 | 整数介于另一表 B1 与 B2 | 扩展内 `type="whole"`，省略 `operator`。两个公式分别引用 `'Source Data'!$B$1` 和 `'Source Data'!$B$2` |

Excel 写出的扩展 URI 包含小写 `4b89`，容器声明 `count="2"`。脱敏副本重存后，解析为命名空间感知的元素树，工作表 `extLst` 与重存前一致。

### 非连续区域与布尔属性

仅修改副本的扩展列表规则。将 `xm:sqref` 改为 `B2 B4`，将 `allowBlank` 改为 `0`，增加 `showDropDown="1"`，移除 `showInputMessage` 和 `showErrorMessage`。

- B2 与 B4 的验证类型均为序列，来源为 `='Source Data'!$A$1:$A$3`，忽略空值与提供下拉箭头均为假。B3 的验证类型返回 `missing value`。
- 重存后工作表 `extLst` 中仅省略了 `allowBlank="0"`，保留 `showDropDown="1"` 与 `B2 B4`。

### 声明值与列表来源

每次从同一份样张生成独立副本，只改 `sheet2.xml` 的一处规则或容器。用 Excel 打开副本，读取验证属性并保存，比较重存前后的 XML。

| 对副本的改动 | 重存结果 |
| --- | --- |
| 把两条扩展规则的容器改为 `count="3"` | 恢复为 `count="2"` |
| 给列表规则的 `xm:sqref` 增加 `edited="1" split="0" adjusted="1" adjust="1"` | 四个属性全部消失，保留 `B2:B4` |
| 列表规则的 `promptTitle`、`prompt`、`errorTitle`、`error` 分别写入 32 个 T、255 个 P、32 个 E、225 个 Z | 四项均原样保留 |
| 将列表规则的 `x14:formula1` 整个替换为下方元素 | B2:B4 移到标准 `dataValidations`，没有 `formula1`。扩展只剩 C2:C4 的整数规则 |
| 同样用下方元素替换第一公式，并将该规则的类型改为 `custom` | B2:B4 移到标准节点，保留 `type="custom"`，没有 `formula1` 或列表文本 |

```xml
<x12ac:list xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac">"Red,Blue","Gold"</x12ac:list>
```

最后两例在保存前读取 B2 至 B4，Excel 对象模型分别报告列表验证和自定义验证，但两者的 `formula1` 都为空。该结果不能证明 Excel 能读取上述列表内容（规则状态：`<x12ac:list>` 存在**规范正文与 XSD 冲突且 Excel 实测未证实读取**，实现取舍需维护者确认）。

## Excel for Mac 16.118.1（16.118.26121929，简体中文）实测

### 失效的目标引用

一份应用属性为 `Microsoft Excel`、版本为 `12.0000` 的文件在第二张工作表中仅有一条扩展列表验证，`x14:formula1/xm:f` 和 `xm:sqref` 均为 `#REF!`。为分离两者的影响，分别复制[跨表验证样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cross-sheet-validation.xlsx)，仅替换 `xl/worksheets/sheet2.xml` 中列表规则的 `xm:sqref` 文本 `B2:B4`，保留原公式 `'Source Data'!$A$1:$A$3`。

| 替换文本 | 打开与 Entry 工作表验证类型读数 | 强制重存后 |
| --- | --- | --- |
| `#REF!` 或首尾各加两个空格（两个副本） | 均无恢复提示。B2、B3、B4 均为 `missing value`，A2 为序列，C2 为整数 | 两份均删除该列表规则，扩展 `count` 从 2 变为 1，仅余 C2:C4。标准 A2:A4 不变 |
| `B2 #REF!` | 提示恢复，选择“否” | 未保存 |

### 提示和错误文本的长度

从[跨表数据验证样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cross-sheet-validation.xlsx)分别复制文件，每份仅设置 `xl/worksheets/sheet2.xml` 中 B2:B4 这条 `x14:dataValidation` 的一个属性。依次测试 `promptTitle`、`errorTitle`、`prompt`、`error`。正常打开时读取 Entry!B2 的验证对象对应属性，强制重存并比较同一条规则。出现内容恢复提示时选择“否”，未取得读数或重存文件。

| 各属性分别写入的文本 | UTF-16 代码单元数 | 打开与对象模型读数 | 重存 XML |
| --- | --- | --- | --- |
| 255 个 A | 255 | 四例均无提示，读到 255 个字符 | 原样保留 |
| 256 个 A | 256 | 四例均提示恢复 | 未保存 |
| 253 个 A 后接一个 😀（U+1F600） | 255 | 四例均无提示，AppleScript 读到 254 个字符 | 末尾字符及其前的 253 个 A 均保留 |
| 254 个 A 后接一个 😀 | 256 | 四例均提示恢复 | 未保存 |
| 254 个 A 后接 `_x0042_` | 解码后 255 | 四例均无提示，读到 255 个字符，末尾为 B | 254 个 A 后接 B |
| 255 个 A 后接 `_x0042_` | 解码后 256 | 四例均提示恢复 | 未保存 |

另将两个标题分别设为 32、33 个 A，错误正文分别设为 225、226 个 A。六例均无恢复提示，读数与重存文本长度均与输入一致。以上结果与按 UTF-16 代码单元计数的上限 255 一致。

### 扩展规则数量

§2.6.3 的 XSD 要求至少一条 `dataValidation`，未限定上限，正文上限为 65,534 条。在[跨表样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cross-sheet-validation.xlsx)的 `sheet2.xml` 中移除标准验证，将扩展规则替换为一组连续的单格列表验证。每条均使用 `type="list"` 和同一 `formula1`（`'Source Data'!$A$1:$A$3`），从 B2 起每行一条，容器 `count` 与实际条数一致。

| 条数 | 打开结果与最后一个目标单元格的验证类型 | 重存 XML |
| --- | --- | --- |
| 3 | 无提示，B4 为序列 | 合并为一条，目标 B2:B4 |
| 65,534 | 无提示，B65535 为序列 | 合并为一条，目标 B2:B65535 |
| 65,535 | 提示恢复，选择“否” | 未保存 |

以上只比较单个扩展容器内的实际条数。未实测多容器或标准验证与扩展验证混合时的总数边界。

## 未实测范围

Windows、Web Excel、Strict 写出、其他规则类型的文本边界、输入法模式和提示窗口坐标均未实测。
