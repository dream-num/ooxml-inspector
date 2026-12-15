# OOXML Inspector

面向程序化读取、单元测试与评测系统的只读 OOXML 检查领域，用于读取 Office 文件的容器结构、关系图、业务语义与底层 XML 事实。

## XML 与容器

**XmlDocument**：
单个 XML 文件解析出的只读 W3C XML 1.0 + 命名空间文档树，保留原始字符串、精确源码切片与行列号。
_Avoid_: XmlView、DOM、原始 XML、ElementTree

**XmlNode**：
`XmlDocument` 中的单个元素节点，提供命名空间感知的属性读取、子节点遍历、后代查询与原始 XML 切片访问。
_Avoid_: XmlElement、节点数据

**Package**：
一个 OPC ZIP 归档及其 `[Content_Types].xml` 清单与包级关系图。
_Avoid_: 归档、压缩包、工作簿文件

**Part**：
`Package` 内按规范化 OPC 路径（如 `/xl/worksheets/sheet1.xml`）寻址的业务资源，包含原始字节、ContentType 与出向关系。
_Avoid_: 条目、成员、流

**Relationship**：
声明在 `.rels` 文件中的有向带类型边，通过唯一关系 ID（如 `rId1`）将源端（`Package` 根或某个 `Part`）指向内部 `Part` 或外部 URI。
_Avoid_: 链接、引用、边

## OOXML 与电子表格领域

**Extension**：
嵌套在 `<extLst>/<ext uri="...">` 内的应用扩展 XML 子树（如 Excel 的 `x14`、`x15`、`xr2` 扩展），按扩展 URI 唯一标识。
_Avoid_: 自定义 XML、扩展块

**Cell**：
工作表中有内容的单元格节点，直接承载解析后的电子表格语义（值、公式、样式索引等），并通过 `rawXml` 保留对应的原始 `<c>` `XmlNode`。
_Avoid_: RawCell、ResolvedCell、CellData
