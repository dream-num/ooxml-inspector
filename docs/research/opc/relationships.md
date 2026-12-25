# OPC 关系声明缺少标识符与目标

`<Relationship>` 必须声明 `Id`、`Type` 和 `Target`。Excel for Mac 16.118.1 可以无修复弹窗打开两份在透视缓存关系中同时省略 `Id` 和 `Target` 的工作簿。

## 规范

- [ECMA-376 Part 2](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 第四版 §9.3.2、§9.3.2.2 与第五版 §6.5.3.3–4 规定，`Relationships` 下可有零到多个 `Relationship`。关系命名空间为 `http://schemas.openxmlformats.org/package/2006/relationships`，不随宿主文档的 Strict / Transitional 变体改变。
- 第五版附录 C.5 `opc-relationships.xsd` 的 `CT_Relationship` 与正文一致，`Id`（`xsd:ID`）在同一关系文件内唯一，`Type` 和 `Target` 均为 `xsd:anyURI`，三者均标为 `use="required"`。`TargetMode` 可省略，正文默认值为 `Internal`，目标应为指向 Part 的相对引用。显式指定 `External` 时允许相对引用或绝对 IRI，仍须声明目标。
- 缺少属性与显式空串有区别。空串不符合 `xsd:ID`，而 `Target` 的声明没有额外的最小长度限制，仍受正文目标引用规则约束。

## Excel for Mac 16.118.1（构建号未记录）实测

### 边界输入读取与重存

据问题 #353 的打开记录，Apache POI 测试集的 `64450.xlsx` 与一份实际业务工作簿均无修复弹窗（0 个对话框）。前者的 `/xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels` 内容如下，后者的三份透视缓存关系文件有同类声明。

```xml
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" TargetMode="External"/>
</Relationships>
```

这两份输入都违反必填属性约束。无弹窗仅说明 Excel 接受文件，无法据此判断该外部关系是否生效或在保存时保留。

## 未实测范围

现有记录只覆盖上述两份文件的打开行为。单独省略属性、显式空串、其他关系类型、Strict、其他平台与宿主应用、对象模型和重存结果均未实测。
