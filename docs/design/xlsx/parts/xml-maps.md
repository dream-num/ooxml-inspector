# 工作簿 XML 映射和单格 XML 表

`wb.parts.xmlMaps()` 沿工作簿的 `xmlMaps` 关系返回 `XmlMapsPart`。`ws.parts.singleXmlCells()` 沿当前工作表的 `tableSingleCells` 关系返回 `SingleXmlCellsPart`。两者独立懒加载，无关系返回 `undefined`，成功后按路径缓存。重复元素的列映射仍通过 `TableColumn.xmlColumnPr` 核查。

```ts
const wb = openWorkbook(bytes)
const maps = wb.parts.xmlMaps()
const cells = wb.worksheetAt(1)?.parts.singleXmlCells()
const first = cells?.singleXmlCells[0]
console.log(maps?.SelectionNamespaces, first?.r, first?.xmlCellPr.xmlPr.xpath)
```

## 声明边界

- `MapInfo` 下的 `schemas` 与 `maps` 按文档顺序读取。属性和单个 `DataBinding` 保留大小写。省略的文件绑定开关保持 `undefined`。命名空间声明、模式标识和映射名称采用 XML 字符串原文，`SchemaLanguage` 依 token 规则折叠 XML 空白。模式内容及绑定的自定义载荷留给 `xmlDocument()`。
- 单格绑定保留表、字段、映射三层及各自的 `extLst`。单格引用保留 A1 原文，字段名和 XPath 解码 `ST_Xstring`。省略的字段名保持 `undefined`。未建模的兼容分支可查所属部件的 XML Tree。
- 只检查本部件的声明。校验模式和单格表各自在本部件内的标识唯一性、两类绑定名的唯一性。按第 2 级保留 XSD 独立声明的文件绑定开关、连接标识和文件绑定名，不按 MS-OI29500 §2.1.856 校验三者依赖或补值，不记诊断。缺少原生脱敏母本，[这些组合未实测](../../../research/xlsx/xml-maps.md#未实测范围)。重复的 `Map.ID` 按顺序保留，不选择引用目标。即使在同一部件内，也不校验 `SchemaID` 的目标。读取不打开数据源，不计算 XPath，不建立单格与表格的反向索引。

## 校验与错误

依据[规范与静态证据](../../../research/xlsx/xml-maps.md)，模式与绑定通配元素按 Office 明确的基数接受零或一项。按[校验宽严分级](../../architecture.md#part-model-校验宽严分级)保留 XSD 的无符号整数、布尔词法、类型名字符串及可选的 `uniqueName`，不强加正文中的模式取值、长度或 ID 范围。

关系重复、外部目标、悬空目标及声明错误在访问相应部件时分别报 `INVALID_XML_MAPS` 或 `INVALID_SINGLE_XML_CELLS`。单格引用格式错误沿用 `INVALID_CELL_REF`。失败不缓存。参见[边界测试](../../../../packages/xlsx/tests/unit/parts/xml-maps.test.ts)与[双表组合样例](../../../../packages/xlsx/tests/integration/xml-maps.test.ts)。
