# 工作簿的计算特性声明

没有公式的工作簿也可以声明 LET 等计算特性。在同一份工作簿中添加 LET 公式后，Excel 写出的特性清单没有变化。要确认某个函数是否出现在公式里，仍需检查公式文本。

## 规范

- [MS-XLSX §2.2.4.11](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e29966e2-5baa-4fcf-84c9-082025e1be13) 将 `workbook/extLst/ext` 的 URI `{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}` 对应到 `calcFeatures`。工作簿的 Strict 和 Transitional 命名空间见[工作簿](workbook.md)。扩展载荷使用 `http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures`。
- [§2.4.82](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c1a60ba0-8af1-4b09-a666-8118f1c39d69) 和 [§2.6.200](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/588fb9e0-e824-4e4f-95ff-b84de746e212) 将该清单定义为工作簿计算时可用的计算特性。按 [§5.22 的 Schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6c4054c8-05a9-49dc-baa9-13e5a6282989)，容器至少有一个 `feature`，每项必须有无命名空间的 `name` 属性，类型为 `xsd:string`，没有枚举或最小长度限制。
- [§2.6.199](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d158be0b-3e69-4226-a78c-a96d3fcee017) 的表格将 LET 特性写作 `Microsoft.com:LET_WF`。下述原生文件的首字母为小写，且还包含表中未列出的名称。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

通过 AppleScript 新建工作簿，将唯一的工作表命名为 Features，在 A1 输入数字 7，保存为 [XLSX 原生样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/calculation-features.xlsx)。脱敏只替换作者、最后修改者并移除本机路径。工作表中只有 A1，没有公式。工作簿的 `calcFeatures` 依次声明以下七项。

```text
microsoft.com:RD
microsoft.com:Single
microsoft.com:FV
microsoft.com:CNMTM
microsoft.com:LET_WF
microsoft.com:LAMBDA_WF
microsoft.com:ARRAYTEXT_WF
```

### 边界输入读取与重存

分别用原生样张的独立副本操作。涉及 XML 的合成输入仅修改 `xl/workbook.xml` 中对应的一个属性。用 Excel 打开、保存、关闭后，对照扩展 URI 和全部名称的顺序。

| 输入或操作 | 重存结果 |
| --- | --- |
| 脱敏后直接重存 | A1 仍为 7，七项及顺序不变 |
| 通过 AppleScript 将 B1 公式设为 `=LET(amount,A1,amount*2)` | 对象模型读出 B1 为 14，文件中公式为 `_xlfn.LET(_xlpm.amount,A1,_xlpm.amount*2)`，缓存值为 14，七项及顺序不变 |
| 仅将 LET 特性改为正文表格的 `Microsoft.com:LET_WF` | 该项消失，其余六项顺序不变 |
| 仅将 LET 特性改为 `example.org:Future` | 该项消失，其余六项顺序不变 |
| 仅将扩展 URI 中的字母全部改为小写 | 重存仍为小写，七项及顺序不变 |
| 先用 openpyxl 3.1.3 的 `load_workbook` 和 `save` 另存 | 第三方文件已无该扩展，Excel 再重存后仍无该扩展 |

以上重存差异仅反映这些文件的写出结果，不能据此推断其他特性名称的大小写规则或 Excel 是否执行了重算。

## 未实测范围

未实测 Windows、网页版 Excel、原生 Strict 写出、其他 Excel 版本及空名称、重复名称的重存行为。
