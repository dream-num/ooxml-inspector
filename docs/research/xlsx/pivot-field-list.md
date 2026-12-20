# 透视表字段列表设置

字段列表的活动选项卡可以单独记录顶层对象。微软公开的零售分析工作簿列出两个对象，均未写出正文要求的类型，符合 XSD 的可选写法。

## 规范

[MS-XLSX §2.2.4.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aafe627a-ed81-4c50-98ef-78084230b952) 把透视表根扩展 URI `{E67621CE-5B39-4880-91FE-76760E9C1902}` 对应到 [§2.4.45](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bb1ec32a-95c3-4c90-9b0d-ff5a4f7dbb02) 的 `pivotTableUISettings`。Strict 与 Transitional 的 SpreadsheetML 主命名空间不同，扩展载荷都使用 `http://schemas.microsoft.com/office/spreadsheetml/2010/11/main`。

- [§2.6.96](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/488b5da9-c4dd-4101-ac84-91ce3597d7bd) 和 [§5.3 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e42bbfd7-2a3d-4308-a4f3-30313fc506b9) 允许先列出零或多个 `activeTabTopLevelEntity`，再写一个可选的 `extLst`。列表容器属于 x15，内部 `ext` 属于 SpreadsheetML。§5.3 引用的是 Transitional 的 `x:CT_ExtensionList`，未单列 Strict 宿主下的写法。两个属性都可省略。关系提醒标志 `relNeededHidden` 默认假。正文将主连接名 `sourceDataName` 定义为 `ST_Xstring`，XSD 标注为 `xsd:string`。
- [§2.6.94](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4a8d1895-2b39-42d2-871e-957957e7cbab) 要求每项指定对象名称和类型，0 表示 OLAP 维度，1 表示工作簿表。XSD 只要求 `name`（字符串），`type` 为可选的无符号整数，默认 0。

## 公开文件核对

解压[透视层次档案中的零售分析工作簿](./pivot-hierarchies.md#公开文件核对)，检查 `xl/pivotTables/pivotTable1.xml`。根级扩展中有一个 `pivotTableUISettings`，依次包含 `name="[Store]"` 和 `name="[Time]"`。两项均省略 `type`。设置未声明主连接名、关系提醒标志或内部扩展列表。

## 未实测范围

公开文件的生成版本未知。桌面会话锁屏，未实测 Excel 原生写出与重存、Strict、显式类型、转义连接名、提醒标志或非法输入。未连接数据源。
