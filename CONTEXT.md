# OOXML Inspector 规范术语表

面向程序化读取、单元测试与评测系统的只读 OOXML 检查领域，用于读取 Office 文件的容器结构、关系图、忠实 OOXML 内存模型、高层 Facade 语义视图与 Part 级底层 XML 事实。

## XML 与容器

**XmlReader**：
`@ooxml-inspector/xml` 提供的零树同步流式拉取游标（经 `readXml` / `readXmlBytes` 创建），以 `readRoot` / `readChildren` / `readText` / `skipElement` 等方法配合普通函数调用完成子树委托解析，直接产出纯只读内存模型。
_Avoid_: SAX 包装、事件流、Delegate 栈

**XmlDocument**：
单个 XML 文件按需解析出的只读 W3C XML 1.0 + 命名空间文档树，保留原始字符串、精确源码切片与完整命名空间上下文，仅在 Part 级逃生舱（`rawXml()`）或独立 XML 检查场景中按需构建。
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

## OOXML 模型与 Facade 分层

**Part Model（Part 忠实模型）**：
按 OOXML 标准对单个 XML Part（如 `workbook.xml`、`sharedStrings.xml`、`styles.xml`、`worksheets/sheet1.xml`）流式解析产出的 1:1 忠实只读内存数据模型，同时通过 `rawPart` 与按需 `rawXml()` 保留该 Part 的无损底层逃生舱。
_Avoid_: RawModel、AST、DTO

**Facade（门面层）**：
建立在 Part 忠实内存模型之上的高层只读门面与语义解释层（如 `Workbook`、`Sheet`、单元格值解引用、样式继承与层叠计算、内建数字格式映射、主题色推导），仅对内存模型做编排与查询，不重新解析 XML，不污染底层忠实数据。
_Avoid_: QueryLayer、Resolver、ViewModel、业务层

**Extension**：
嵌套在 `<extLst>/<ext uri="...">` 内的应用扩展 XML 子树（如 Excel 的 `x14`、`x15`、`xr2` 扩展），按扩展 URI 唯一标识，通过所属 Part 的 `rawXml()` 无损读取。
_Avoid_: 自定义 XML、扩展块

**Cell**：
工作表 `<sheetData>` 中单个 `<c>` 元素的忠实只读数据对象（坐标、原始类型 `t`、样式索引 `s`、值 `<v>`、公式 `<f>`、内联串 `<is>` 与元数据索引等）；语义化标量值与最终样式通过 Facade 按需获取。
_Avoid_: RawCell、ResolvedCell、CellData
