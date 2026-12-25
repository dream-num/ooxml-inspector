# 标准数据验证的列表文本与兼容性分支

Excel for Mac 16.115.3 能读取标准 `dataValidation` 中直接声明或经 `mc:Choice` 选中的 `x12ac:list`。实测输入 `"Red,Blue","Gold"` 重存为 `<formula1>"Red,Blue,Gold"</formula1>`。16.118.1 能打开列表在公式之前的文件，交换两者顺序后提示修复。

## 规范

- [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.3.1.32 及 Part 1、Part 4 的 `sml.xsd` 中，标准 `CT_DataValidation` 依次允许 `formula1` 和 `formula2` 各零或一次，类型为 `ST_Formula`（基于 `ST_Xstring`）。Strict 和 Transitional 的主命名空间不同，两版序列均未列出 `x12ac:list`。
- ECMA-376 Part 3 §10.2.1–3 规定，`mc:AlternateContent` 包含一个或多个 `mc:Choice`，末尾可有一个 `mc:Fallback`。`Requires` 是非空的空白分隔前缀列表，前缀须在该处绑定。应用按文档顺序选取首个能理解全部所需命名空间的分支。没有匹配时使用回退分支，缺少回退分支时内容为空。
- [MS-XLSX §2.4.66](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/de43f3b8-5c1b-4e5c-96a7-7f18e7bcdb6c) 在 `http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac` 中声明 `list`，XSD 类型为 `ST_Xstring`。正文限定用于 `custom` 或 `list` 验证中需要引号的列表项，表示第一个公式。该节未说明在标准规则中与 `formula1` 并存时的顺序和取舍。下文的整数验证超出正文所述用途。[x14 数据验证](./x14-data-validations.md)的重存结果另列。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 边界输入读取与重存

以[固定列表样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/validation-local-list.xlsx)为母本。每份副本只替换 `xl/worksheets/sheet2.xml` 中 A2:A4 这条 `dataValidation` 的 `<formula1>"Yes,No"</formula1>`。下列输入中 `x12ac` 绑定上述扩展命名空间，`alt` 绑定 Excel 不支持的命名空间。

```xml
<mc:AlternateContent>
  <mc:Choice Requires="x12ac"><x12ac:list>"Red,Blue","Gold"</x12ac:list></mc:Choice>
  <mc:Fallback><formula1>"Yes,No"</formula1></mc:Fallback>
</mc:AlternateContent>
```

三份合成输入均无修复提示，重存后 B2:B4 的对照规则均保留 `<formula1>"Yes,No"</formula1>`。

| A2:A4 的输入 | A2 验证结果 | A2:A4 重存结果 |
| --- | --- | --- |
| 上述兼容性分支 | 分别接受 `Red`、`Blue`、`Gold`，拒绝把 `Red,Blue` 作为单项 | `<formula1>"Red,Blue,Gold"</formula1>` |
| 仅改为 `Requires="alt"` | 接受 `Yes`、`No` | `<formula1>"Yes,No"</formula1>` |
| 直接声明 `<x12ac:list>"Red,Blue","Gold"</x12ac:list>` | 分别接受 `Red`、`Blue`、`Gold` | `<formula1>"Red,Blue,Gold"</formula1>` |

## Excel for Mac 16.118.1（16.118.26121929，zh-CN）实测

### 边界输入读取与重存

沿用[同一母本](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/validation-local-list.xlsx)，只改动 `xl/worksheets/sheet2.xml` 中 A2:A4 的第一条 `dataValidation`。除标明整数验证的两行外，均保留 `type="list"`。表中列表指 `<x12ac:list>"Red,Blue","Gold"</x12ac:list>`，原公式指 `<formula1>"Yes,No"</formula1>`。

| 输入（按子元素顺序） | 打开与重存 |
| --- | --- |
| 列表、原公式 | 无修复提示，只写出 `<formula1>"Red,Blue,Gold"</formula1>` |
| 原公式、列表 | 提示修复，取消打开，未保存 |
| `<x12ac:list/>` | 无修复提示，写出无子元素的 `dataValidation` |
| `type="whole"`，直接声明列表 | 无修复提示，写出 `<formula1>"Red,Blue,Gold"</formula1>` |
| `type="whole"`，兼容性分支后接第二个公式（下例一） | 无修复提示，写出 `<formula1>2</formula1><formula2>10</formula2>` |
| 兼容性分支含空回退（下例二） | 无修复提示，写出无子元素的 `dataValidation` |

例一的整数验证子元素如下。

```xml
<mc:AlternateContent>
  <mc:Choice Requires="alt"><formula1>1</formula1></mc:Choice>
  <mc:Fallback><formula1>2</formula1></mc:Fallback>
</mc:AlternateContent>
<formula2>10</formula2>
```

例二的列表验证子元素如下。

```xml
<mc:AlternateContent>
  <mc:Choice Requires="alt"><x12ac:list>"Red,Blue","Gold"</x12ac:list></mc:Choice>
  <mc:Fallback/>
</mc:AlternateContent>
```

## 未实测范围

Windows Excel、Excel for the Web、Strict 工作簿、多个 `mc:Choice`、嵌套或重复的 `mc:AlternateContent`、省略 `mc:Fallback`、空 `mc:Choice`、直接声明与分支内同名公式并存、重复 `x12ac:list`、在 `formula2` 后声明 `x12ac:list` 或 `mc:AlternateContent`、列表文本含 `_xHHHH_` 转义序列均未实测。
