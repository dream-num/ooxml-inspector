# 自定义数据与标签

同一份演示文稿中，两页的标签引用都写成 `rId1`，目标却不同。另有样张同时在主部件、幻灯片对象和母版对象上声明了标签。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §19.3.1.17–18、§19.3.1.47 及 Part 1、Part 4 的 `pml.xsd` 定义了 `CT_CustomerDataList`。演示文稿根 `p:presentation`、画布 `p:cSld` 和对象应用属性 `p:nvPr` 各可有一个 `p:custDataLst`。其中先允许零到多个 `p:custData`，再允许一个可省略的 `p:tags`。两种元素均须声明 `r:id`，没有子元素。

Strict 和 Transitional 的关系属性命名空间分别为 `http://purl.oclc.org/ooxml/officeDocument/relationships` 和 `http://schemas.openxmlformats.org/officeDocument/2006/relationships`。两版 `shared-relationshipReference.xsd` 的 `ST_RelationshipId` 都基于 `xsd:string`，未要求最短长度或折叠空白。关系 ID 在声明所在部件的关系表内查找。

§13.3.12 规定 `tags` 关系指向包内的用户定义标签部件，正文列出演示文稿和幻灯片两种来源。§19.3.3.1–2 和 XSD 规定 `p:tagLst` 包含零到多个 `p:tag`，每项的 `name` 与 `val` 均为必填字符串。§15.2.5 另描述了 `customXml` 关系及任意 XML 载荷。

## 公开文件检查

逐一对照以下文件的 `p:custDataLst`、来源部件的关系表和目标 XML。所有引用都是 `p:tags`，九个目标均通过对应的 `pml.xsd` 校验（lxml 6.1.1、libxml2 2.14.6）。其中三份文件含 §13.3.12 来源清单之外的幻灯片母版关系。

| 样张 | 来源与关系 ID | 目标（相对 `ppt/tags/`） |
| --- | --- | --- |
| [Apache POI 演示文稿](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/aascu.org_workarea_downloadasset.aspx_id%3D5864.pptx) | `slide24.xml` 和 `slide25.xml` 的画布各用 `rId1` | 依次为 `tag1.xml`、`tag2.xml` |
| [bug65228](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/bug65228.pptx) | 主部件 `rId7`，母版对象 `rId10` | `tag1.xml`、`tag2.xml` |
| [bug65551](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/bug65551.pptx) | 主部件 `rId7`，母版对象 `rId3` | `tag1.xml`、`tag2.xml` |
| [Open XML SDK 的 EmptySlide](https://github.com/dotnet/Open-XML-SDK/blob/431ab05cf160248cc3885a4a766026d4f8243792/samples/Linq/SvgExample/Content/EmptySlide.pptx) | 主部件 `rId3`，母版对象 `rId14`，幻灯片对象 `rId2` | `tag1.xml`、`tag2.xml`、`tag3.xml` |

## 未实测范围

未确认上述文件的生成软件版本，未观察到 `p:custData` 的原生实例。PowerPoint 打开其他测试副本时超时，无法访问窗口确认状态，未实测原生写出或重存、空关系 ID 的处理与标签编辑。
