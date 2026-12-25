# OOXML Inspector 规范术语表

面向程序化读取、单元测试与评测系统的只读 OOXML 检查领域，用于读取 Office 文件的容器结构、关系图、高层语义 Facade、OOXML 忠实 Part Model 与 Part 级按需 XML Tree。

## XML 与容器

**XmlReader**：
`@ooxml-inspector/xml` 提供的零树同步流式拉取游标（经 `readXml` / `readXmlBytes` 创建），以 `readRoot` / `readChildren` / `readText` / `collectText` / `skipElement` / `readNode` 等方法配合普通函数调用完成子树委托解析，直接产出纯只读内存模型（需要局部保留未知子树时通过 `readNode()` 提取独立 `XmlNode`）。
_Avoid_: SAX 包装、事件流、Delegate 栈

**XmlDocument**：
单个 XML 文件按需解析出的只读 W3C XML 1.0 + 命名空间文档树，保留原始字符串、精确源码切片与完整命名空间上下文，用于 Part 级 XML Tree（`xmlDocument()`）或独立 XML 检查场景。
_Avoid_: XmlView、DOM、原始 XML、ElementTree

**XmlNode**：
`XmlDocument` 中的单个元素节点，提供命名空间感知的属性读取、子节点遍历、后代查询与源码切片访问。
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

## 三层检查视图（Facade / Part Model / XML Tree）

**Facade（门面层）**：
建立在 Part Model 之上的高层只读语义视图，统一采用 `F*` 前缀命名（如 `FWorkbook`、`FWorksheet`、`FChartsheet`、`FCell`、`FStyle`，具体公开契约见对应格式包的设计文档），负责跨 Part 解引用、样式继承与层叠、内建数字格式映射与主题色推导等内存编排，不重新解析 XML，不污染底层忠实数据；Part 级下钻统一经 `.parts`，元素级下钻统一经 `.partModel`。
_Avoid_: Layer 2、QueryLayer、Resolver、ViewModel、业务层

**Part Model（Part 忠实模型）**：
按 OOXML 标准对单个 XML Part（如 `workbook.xml`、`styles.xml`、`worksheets/sheet1.xml`、`theme1.xml`、`chart1.xml`）流式解析产出的 1:1 忠实只读内存数据模型，保留原始标签/属性名与省略状态（`undefined`），同时通过 `diagnostics` 暴露该 Part 的非致命规范违背诊断，通过 `rawPart` 与按需 `xmlDocument()` 保留向 XML Tree 下钻的能力。
_Avoid_: Layer 1、RawModel、AST、DTO

**PartDiagnostic**：
由 `@ooxml-inspector/opc` 定义，挂载于 `Relationships.diagnostics` 或 `XmlPartModel.diagnostics` 的非致命 OOXML 规范违背记录（按 XSD 约束分类的 `code`、`path`、`message`，以及可选的元素本地名 `element`、属性本地名 `attribute` 和原文 `rawValue`），用于记录桌面 Office 静默打开的 XSD 违规写法及[第 3 级明确登记的关系例外](./docs/design/architecture.md#part-model-校验宽严分级)。顶层门面（`wb.diagnostics()` / `pres.diagnostics()`）只读聚合 OPC 关系与已缓存业务 Part 的诊断。
_Avoid_: OoxmlWarning、LintError、ParserWarning

**XML Tree（XML 树）**：
Part 级按需懒解析并缓存的命名空间感知只读树（经 `xmlDocument()` 返回 `XmlDocument` / `XmlNode`，配合 `rawPackage` 访问底层 OPC `Package`），平时零树开销，用于检查未建模区块、`<extLst>` 私有扩展或包内任意自定义 Part。
_Avoid_: Layer 0、Layer 3、Raw XML、rawXml、rawXMLNode、DOM

**Extension**：
嵌套在 `<extLst>/<ext uri="...">` 内的应用扩展条目（如 Excel 的动态数组 `xda`、`x14`、`x15`、`xr2` 扩展），按扩展 URI 唯一标识：已建模扩展在对应 Part Model 的 `extLst` 中以强类型判别联合分支返回（如 `DynamicArrayPropertiesExtension`），未建模扩展以 `UnknownExtension` / `UnknownDrawingExtension`（`type: 'unknown'` + `uri` + 独立 `XmlNode`）无损保留，也可通过所属 Part 的 XML Tree（`xmlDocument()`）查看上下文。
_Avoid_: 自定义 XML、扩展块

**Cell**：
工作表 `<sheetData>` 中单个 `<c>` 元素的忠实只读数据对象（坐标、原始类型 `t`、样式索引 `s`、值 `<v>`、公式 `<f>`、内联串 `<is>` 与元数据索引等）；语义化标量值、直接声明的样式与坐标基础样式通过 Facade 按需获取。
_Avoid_: RawCell、ResolvedCell、CellData

## 规范变体与样张来源

**Strict / Transitional**：
ECMA-376 定义的两套命名空间与词法变体（涵盖 SpreadsheetML、DrawingML 等子规范的命名空间 URI、百分比词法及受限元素差异）；解析器按对应标准显式区分，不混用或静默抹平。
_Avoid_: 新旧版 XML、兼容模式

**Fixture（测试样张）**：
按产出者与加工链路归类的验证用 Office 文件，分为四类来源：`excel-native`（Excel 原生写出）、`excel-resaved`（合成或第三方输入经 Excel 重存）、`synthetic`（直接构造或改写 XML/包结构的合成输入）、`third-party`（第三方库或软件直接生成）；具体判定与登记规则见对应格式包的样张清单。
_Avoid_: 无来源区分的“样例文件”或“测试表”、人工、手工、手动
