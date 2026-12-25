# 工作簿 XML 映射与工作表单格绑定

工作簿存放 XML 模式与映射定义。非重复元素或属性的单格绑定按工作表分开存放，重复元素的列映射保存在表格部件。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §12.3.6、§12.3.19 和 §12.3.21 分别定义这三类部件。工作簿至多有一条 `xmlMaps` 隐式关系，工作表各自至多有一条 `tableSingleCells` 隐式关系。两份包内 XML 的根分别为 `MapInfo`、`singleXmlCells`，与 [MS-OI29500 §2.1.8](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/af4b5f43-ab98-4970-bd5a-e569ff550042)、[§2.1.10](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/739cf85b-b45b-4850-ba8f-6f7b737607be) 的 Office 写法一致。Strict 和 Transitional 的 SpreadsheetML 主命名空间和 OfficeDocument 关系前缀不同，以下结构在两份 `sml.xsd` 中一致。

### 工作簿映射

- §18.16.1–4 和附录 A.2 要求 `MapInfo` 写出 `SelectionNamespaces`，先有至少一个 `Schema`，再有至少一个 `Map`。模式的 `ID` 必填，`SchemaLanguage` 是 `xsd:token`。映射须声明数字 ID、名称、根元素、模式 ID 及五个布尔属性，可附一个 `DataBinding`。布尔值的 XSD 词法包括 0 和 1，[MS-OI29500 §2.1.857](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/b99c81f1-268a-460a-96cc-4bbbe2ddf7c5) 仅列 true 和 false，并收窄 ID 和字符串长度。
- `DataBindingLoadMode` 必填。正文列出 0–4，XSD 使用 `unsignedInt`。绑定名和文件绑定名各自唯一。[§2.1.856](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/e4645280-7ae0-48c0-b82e-f72096eaca48) 指出 `FileBinding` 的默认值为 false。为真时须指定 `ConnectionID`，否则须省略该标识和 `FileBindingName`。
- `Schema` 和 `DataBinding` 的 XSD 各有一个 `xsd:any`，未写 `minOccurs`，默认至少一个元素。[§2.1.858](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/472cffc1-22ad-47cd-ba49-f24a14e565fe) 和 §2.1.856 明确 Office 允许零个。§18.16 的示例也有自闭合的 `DataBinding`。模式可以带混合文本。

§18.16.4 明确模式 ID 唯一，§18.16.2 仅描述映射的数字标识，未声明唯一性。附录 A.2 中两者分别为字符串和无符号整数，未声明唯一键。

两版 `sml.xsd` 在 `CT_DataBinding` 上把 `FileBinding`、`ConnectionID` 和 `FileBindingName` 分别声明为可选布尔值、无符号整数与字符串，未规定三者之间的依赖。

### 单格绑定

§18.5.2 和附录 A.2 要求至少一个 `singleXmlCell`，含表 ID、A1 引用和连接 ID。§18.5.2.1 称表 ID 为唯一标识，XSD 只限定为无符号整数，未在此处指定跨工作表的唯一性范围。每项依次包含一层 `xmlCellPr` 及一层 `xmlPr`，三层都允许尾部 `extLst`。字段 ID 建议为 1。映射 ID、XPath 和类型名必填。`xpath` 和 `uniqueName` 为 `ST_Xstring`。§18.18.93 描述 XML Schema 内建类型名，XSD 的 `ST_XmlDataType` 仅限制为字符串。

[MS-OI29500 §2.1.685](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5da2bd53-cc85-40b2-821c-dcb841fe740e) 及 [§2.1.687](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/cbb4061e-0496-4dd2-94f5-cacadf834a0a) 收窄了表、连接、映射 ID 的数值范围和 XPath 长度。[§2.1.686](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/c4068cc3-c49f-4d34-bbfc-4fe10a1a689d) 要求 1–255 个字符的 `uniqueName`，XSD 允许省略。

## 未实测范围

缺少可独立重存的原生 XML 映射脱敏母本。只删除连接标识、关闭文件绑定而保留连接标识、未声明开关却给出文件绑定名的副本在桌面 Excel 中均未实测。早期调查期间桌面会话锁屏，未在 Excel 中验证原生写出、重存、Strict、空通配载荷及正文与 XSD 的边界差异。未执行连接、导入或导出。
