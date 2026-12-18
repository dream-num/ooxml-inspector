# 透视表定义中的值行、替代文字与布局默认值

Excel 在同一张透视表的两条扩展中分别保存值行可见性和布局默认值。原生样张中一条声明 `hideValuesRow="1"`，另一条只含空元素。把前者改为 0 后重存，Excel 省略了整条值行扩展。

## 规范

[MS-XLSX §2.2.4.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aafe627a-ed81-4c50-98ef-78084230b952) 规定[透视表定义](pivot-table.md)根级 `extLst` 中的载荷。以下 URI 各对应一个子元素。Strict 和 Transitional 主命名空间不同，两条扩展各用固定的命名空间。

| 扩展 URI | 子元素 | 命名空间 |
| --- | --- | --- |
| `{962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2}` | `x14:pivotTableDefinition` | `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main` |
| `{747A6164-185A-40DC-8AA5-F01512510D54}` | `xpdl:pivotTableDefinition16` | `http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout` |

[x14 定义 §2.6.32](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4fa0ac53-1c40-475f-ad76-d06c604df3e3)的属性均可省略。XSD 依次允许 `pivotEdits`、`pivotChanges`、`conditionalFormats` 各出现零次或一次，三者均在 x14 命名空间中。

- `hideValuesRow` 为真时隐藏值行。`fillDownLabelsDefault` 表示后续添加字段时的标签填充默认值。两者与 `visualTotalsForSets`、`calculatedMembersInFilters`、`enableEdit`、`autoApply` 都是默认值为假的布尔属性。
- `altText`、`altTextSummary` 和 `weightExpression` 均为 `ST_Xstring`。正文限制替代文字和摘要各最多 2,000 个字符，权重表达式最多 65,535 个字符。
- [分配方法 §2.7.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5fe752fb-f150-47be-9a98-9cb94e4d2543)允许 `equalAllocation`、`equalIncrement`、`weightedAllocation` 和 `weightedIncrement`。`allocationMethod` 默认取 `equalAllocation`。

[布局默认值 §2.6.156](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b94bb26d-3aed-4f93-9779-6375f4c2e837)及[对应 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/9b107b7d-1fe8-476f-9ba5-f237ceaf6a0e)定义三个可选布尔属性，首字母均大写。`EnabledSubtotalsDefault` 和 `SubtotalsOnTopDefault` 默认真，`InsertBlankRowDefault` 默认假。该元素没有子元素。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[报表筛选样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-page.xlsx)在 Sales 表按 Product 筛选 Tea。解包查看 `xl/pivotTables/pivotTable1.xml`，`pivotTableStyleInfo` 后的扩展依次含 `x14:pivotTableDefinition hideValuesRow="1"` 和空的 `xpdl:pivotTableDefinition16`。第一条 URI 的 `4c93` 中使用小写 c。重存独立副本后两处声明保持一致。§2.2.4.5 所列 URI 使用大写 C，本次未实测单独改变大小写是否影响 Excel 读取。

### 边界输入读取与重存

每次复制原生文件，只改表中所列属性，打开并保存副本后核对同一份透视表定义。

| 合成输入 | 重存结果 |
| --- | --- |
| `hideValuesRow="0"` | x14 定义扩展消失，布局默认值扩展保留空元素 |
| `fillDownLabelsDefault="1"` | 保留 1 和原有的 `hideValuesRow="1"` |
| `altText="Sales _x0026_ Tea"` 和 `altTextSummary="Regional sales"` | 替代文字写为 `Sales &amp; Tea`，摘要不变 |
| `EnabledSubtotalsDefault="0"` | 保留 0 |
| `SubtotalsOnTopDefault="0"` | 保留 0 |
| `InsertBlankRowDefault="1"` | 保留 1 |

在 x14 定义只有值行属性的样张里，显式的 0 与规范默认值相同。省略整条扩展是本次重存观察到的写法，§2.6.32 未要求按这种方式写出。

[组合重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/pivot-layout.xlsx)同时设置标签填充、替代文字、摘要、底部分类汇总和插入空行的默认值。Excel 重存后仍省略 `EnabledSubtotalsDefault`，另两项布局属性分别为 0 和 1。脱敏后再次重存，两条扩展的属性读数不变。

在组合重存样张的独立副本中，每次只改 `xl/pivotTables/pivotTable1.xml` 的一项 x14 属性，使用重复的 ASCII 字母 A。三种超限输入均在打开时提示恢复，选择“否”后没有重存件。

| 属性 | 原样保留的长度 | 提示恢复的长度 |
| --- | ---: | ---: |
| `altText` | 2000 | 2001 |
| `altTextSummary` | 2000 | 2001 |
| `weightExpression` | 65535 | 65536 |

## 未实测范围

未实测 Windows、网页版、原生 Strict 写出、OLAP 与模拟分析、非 ASCII 字符的长度边界、嵌套条件格式、添加字段后的布局和屏幕显示。
