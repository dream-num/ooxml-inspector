# 工作表自定义属性

属性名在工作表 XML 中，值存放在同包内的独立部件中。即使值使用 XML，规范也没有为它指定根元素或命名空间。

## 规范

- [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §12.3.5 允许工作表关联零个或多个自定义属性部件。关系类型以 `/customProperty` 结尾，目标必须位于包内。内容类型和编码由应用决定，XML 只是建议格式。该部件不得再与 ECMA-376 定义的部件建立关系。
- §12.3.5 将来源描述为隐式关系，§18.3.1.22–23 和附录 A.2 的 `CT_CustomProperty` 则明确通过必填的 `r:id` 指定值的目标。属性名 `name` 必填，类型为 `ST_Xstring`。关系 ID 为 `ST_RelationshipId` 字符串。Strict 使用 `http://purl.oclc.org/ooxml/officeDocument/relationships`，Transitional 使用 `http://schemas.openxmlformats.org/officeDocument/2006/relationships`。
- 两版 XSD 都在 `colBreaks` 之后、`cellWatches` 之前允许一个可选的 `customProperties`，出现时至少包含一个 `customPr`。标准未规定名称的唯一性。[MS-OI29500 §2.1.606](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/8657e067-40fd-46f9-8717-2bab6fea07aa) 要求 Office 忽略大小写判断唯一，未指定语言区域。

## 最小合成输入

在含 `sheetData` 的工作表中添加下列声明。令工作表的 `rId7` 关系指向包内 `../values/data.bin`，载荷字节为 `FF 00 42 FE`。依次改动关系目标、移除声明或增加名称为 `market` 的第二项，即可分别核对悬空引用、未引用的关系和重名边界。

```xml
<customProperties xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <customPr name="Market" r:id="rId7"/>
</customProperties>
```

用 lxml 分别加载 Strict 和 Transitional 的 `sml.xsd`，在 `sheetData` 之后加入上述容器。两版都接受带不同关系 ID 的 `Market` 和 `market` 同时出现，也接受两个必填属性的值均为空串。给 `customPr` 加入正文或单个空格时，两版均拒绝，因为该元素的内容模型为空。

## 未实测范围

桌面会话锁屏，现有样张未找到工作表自定义属性。未实测 Excel 原生写出与重存、Strict、实际载荷编码、未引用关系、重名输入和非 ASCII 名称的大小写比较。Office 的比较规则是否依赖语言区域尚无实测依据。
