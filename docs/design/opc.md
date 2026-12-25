# `@ooxml-inspector/opc` 模块设计

`@ooxml-inspector/opc` 是基于 **ECMA-376 Part 2（Open Packaging Conventions，OPC）** 的只读容器包，完全格式中立，可用于 `.xlsx`、`.docx`、`.pptx` 以及任意标准 OPC 包（如 `.3mf`、`.nupkg`）。

整体架构位置见 [architecture.md](./architecture.md)，规范术语见 [CONTEXT.md](../../CONTEXT.md)。

## 1. 职责边界

### 负责范围（纯 ECMA-376 Part 2）
- **ZIP 解包与安全检查**：打开时通过 `fflate.unzipSync` 同步解包入内存，在解压前拦截路径穿越、重复条目、不支持的压缩算法与体积超限。
- **OPC Part 寻址与路径规范化**：统一前导 `/` 的 POSIX 路径、消解 `.` 与 `..`、按 ASCII 大小写不敏感匹配。
- **`[Content_Types].xml` 忠实解析**：通过 `@ooxml-inspector/xml` 的 `readXmlBytes` 忠实保留全部 `<Default>` 与 `<Override>` 的原始属性值与文档顺序，提供按 Override 优先于 Default 的 `resolve(partPath)` 查询与按需懒解析的 `xmlDocument(): XmlDocument`。
- **`.rels` 忠实解析**：通过 `readXmlBytes` 解析归档内的全部 `.rels` 文件（含包级根关系 `/_rels/.rels`、各业务 Part 关系与孤儿 `.rels`），每份 `.rels` 对应一个 `Relationships` 对象（提供 `diagnostics` 与按需 `xmlDocument(): XmlDocument`）；单条 `Relationship` 1:1 保留 XML 4 个原始属性（省略 `TargetMode` 时为 `undefined`），目标路径解析由 `Package` / `Part` 的寻址方法完成。
- **核心属性 Part（`docProps/core.xml`）忠实解析**：按 ECMA-376 Part 2 §11 通过 `Package.coreProperties()` 按需流式解析 15 个核心属性（`cp:*`、`dc:*`、`dcterms:*`）并提供按需 `xmlDocument(): XmlDocument`（`<cp:keywords>` 聚合文本提供便捷读取；如需检查罕见的多语种混合 `<cp:value xml:lang="...">` 边界，直接访问 `xmlDocument()`）。
- **原始内容读取**：提供 `Part.bytes()` 与 `Part.text()`，以及面向底层 ZIP 条目的 `Package.entries()` / `Package.entry(path)`。

### 明确不做（交由 `@ooxml-inspector/xml` 或上层格式包）
- 不重复封装底层 XML 解析器：全包统一通过 `@ooxml-inspector/xml` 的 `readXmlBytes` 读取 `[Content_Types].xml` 与 `*.rels`，不在打开容器时构建任何 `XmlDocument` 树，也不在单条 `Relationship` 上持有 `XmlNode`。
- 不在 `Part` 上绑定 XML 解析语义（OPC `Part` 可能是二进制图片或嵌入对象）；XML 业务 Part 的 `xmlDocument()` 由上层格式包负责。
- 不含任何 Office 概念：无 SpreadsheetML/WordprocessingML/PresentationML/`x14` 命名空间、无 `mc:AlternateContent`（Part 3 MCE）、无 `extLst`、无 `officeDocument()` 入口假设、无 Strict/Transitional 关系 URI 归一化（`Relationship.type` 保留 `.rels` 中的原始 URI）。
- 不识别或解密加密 OLE 复合文档（非 ZIP 容器统一归为 `NOT_A_ZIP`）。

## 2. 分层视图模型

OPC 规范将 ZIP 内的文件分为三类角色：`[Content_Types].xml`（类型清单）、`*.rels`（Relationships Part）与业务 `Part`（节点资源）。本包对外提供**分层视图**：

- **`Package.entries()` / `Package.entry(path)`**：访问 ZIP 内的全部原始条目（包含 `[Content_Types].xml` 与 `*.rels`）。
- **`Package.parts()` / `Package.part(path)`**：仅返回业务 `Part`（排除 `[Content_Types].xml` 与 `*.rels`）。
- **`Package.contentTypes()`**：返回 `[Content_Types].xml` 忠实模型（`defaults`、`overrides`、`resolve(partPath)`、按需 `xmlDocument()`）。
- **`Package.relationshipsParts()` / `Package.relationshipsPart(path?)` / `Part.relationshipsPart()`**：访问任意 `.rels` 文件的忠实 `Relationships` 模型（含按需 `xmlDocument()`）。
- **`Package` / `Part` 关系导航方法**：`relationships()`、`relationship(id)`、`resolveRelTarget(id)`、`resolveRel(id)`、`relatedParts(type?)`。

```mermaid
flowchart LR
    Bytes["Uint8Array (OPC ZIP 字节)"] --> Zip["zip.ts: ZIP 安全解包与条目索引"]
    Zip --> Path["path.ts: OPC 路径规范化与相对目标解析"]
    Zip --> CT["content-types.ts: 流式解析 [Content_Types].xml"]
    Zip --> Rels["relationships.ts: 流式解析全部 *.rels"]
    Path --> Pkg["package.ts: Package 与 Part 装配及导航"]
    CT --> Pkg
    Rels --> Pkg
```

## 3. 内部模块划分

| 模块 | 职责 | 外部依赖 |
| --- | --- | --- |
| `src/diagnostics.ts` | 格式无关的 `PartDiagnostic` 与 `PartDiagnosticCode` 类型，供 OPC 和上层共用 | 无 |
| `src/errors.ts` | `OpcError` 及错误码定义 | 无 |
| `src/path.ts` | OPC Part 路径规范化、合法性检查、`.rels` 路径推导、相对/绝对 `Target` 解析 | 无 |
| `src/zip.ts` | 通过 `fflate.unzipSync` 及其 `filter` 回调同步解包入内存，跳过目录占位项并拦截重复条目、路径穿越、非法压缩方式与体积超限 | `fflate` |
| `src/content-types.ts` | 通过 `readXmlBytes` 忠实解析 `[Content_Types].xml` 的 `<Default>` 与 `<Override>`，并按需懒解析 `xmlDocument()` | `@ooxml-inspector/xml` |
| `src/relationships.ts` | 通过 `readXmlBytes` 忠实解析单份 `.rels` 为 `Relationships`（含按需 `xmlDocument()`） | `@ooxml-inspector/xml` |
| `src/core-properties.ts` | 通过 `readXmlBytes` 按需忠实解析 ECMA-376 Part 2 §11 核心属性（`docProps/core.xml`，含按需 `xmlDocument()`） | `@ooxml-inspector/xml` |
| `src/package.ts` | 装配 `Package`、`Part`、全部 `.rels` 校验与关系图导航，提供入口 `openPackage` | 内部模块 |

## 4. 核心机制

### 4.1 ZIP 安全解包（`src/zip.ts`）
打开包时使用 `fflate.unzipSync` 将文件条目同步解压到内存，并通过 `filter` 回调在解压每个条目前先做前置校验：
- **跳过目录占位项**：忽略以 `/` 或 `\` 结尾的空目录条目。
- **拦截重复条目**：按规范化后的 ASCII 小写路径去重检测，发现重复条目立即抛出 `OpcError('DUPLICATE_ZIP_ENTRY')`，避免普通对象 map 静默覆盖。
- **体积与路径保护**：拒绝空路径或 `..` 路径穿越；仅允许 `STORED(0)` 与 `DEFLATE(8)`；解压前后均校验单条目与累计字节数不超过 `maxUncompressedBytes`（默认 200 MiB）。
- **解压隔离边界**：解压实现隔离在 `src/zip.ts` 内，后续若面对大体积媒体或工作簿内存压力，可在不改变对外 `Package` / `Part` API 的前提下切换为按需懒解压。

### 4.2 OPC 路径与大小写规则（`src/path.ts`）
- **规范化**：统一为前导 `/`、使用 `/` 分隔、消解 `.` 与 `..` 的形式（如 `/xl/worksheets/sheet1.xml`）；对象同时保留 `rawEntryName` 记录 ZIP 原始条目名。
- **ASCII 大小写不敏感查找**：`pkg.part(path)`、`pkg.entry(path)`、`pkg.relationshipsPart(path)` 与 `contentTypes.resolve(path)` 均按 ASCII 大小写不敏感匹配，且同时接受带或不带前导 `/` 的入参；`part.path` 保持原始大小写。
- **`.rels` 路径推导**：包根关系固定为 `/_rels/.rels`；任意 Part `/a/b/foo.xml` 的关系文件固定为 `/a/b/_rels/foo.xml.rels`。

### 4.3 `[Content_Types].xml` 与 `.rels`（`src/content-types.ts`、`src/relationships.ts`）
- **`[Content_Types].xml`**：根元素必须为命名空间 `http://schemas.openxmlformats.org/package/2006/content-types` 的 `<Types>`，子元素仅允许无嵌套子元素的 `<Default>` 与 `<Override>`，遇到未知元素或非法嵌套抛出 `OpcError('INVALID_CONTENT_TYPES')`。`defaults` 与 `overrides` 按 XML 文档顺序原样保留原始 `Extension` 大小写与 `PartName` 文本；内部按 ASCII 小写去重校验并支持 `resolve(partPath)`（`<Override>` 优先于 `<Default>`）。
- **`.rels`**：根元素必须为命名空间 `http://schemas.openxmlformats.org/package/2006/relationships` 的 `<Relationships>`，子元素仅允许无嵌套子元素的 `<Relationship>`，遇到未知元素或非法嵌套抛出 `OpcError('INVALID_RELS')`；同一 `.rels` 内出现重复的非空 `Id` 抛出 `OpcError('DUPLICATE_RELATIONSHIP_ID')`。
- **不完整的关系声明**：依据[规范与 Excel 打开记录](../research/opc/relationships.md)，按[第 3 级](./architecture.md#part-model-校验宽严分级)处理。对所有关系类型，若 `Id` 或 `Target` 缺失或为空串，跳过该条关系，不补造标识符或目标。`Relationships.relationships` 和按 ID 查找均只返回完整声明，原始声明仍可通过 `xmlDocument()` 核对。
  - `Relationships.diagnostics` 按文档顺序为每个缺失或空属性记录一条 `MISSING_REQUIRED_ATTRIBUTE`，`path` 为该 `.rels` 的规范化路径，`element` 为 `Relationship`。两项同时缺失时先记 `Id` 再记 `Target`。缺失时省略 `rawValue`，显式空串保留 `rawValue: ''`。
  - 跳过声明前仍检查 `Type` 非空、`TargetMode` 枚举、子元素和非空内部目标路径。非空 `Id` 即使缺少目标也参与重复检查。上层按需解引用时，引用被跳过的关系与引用不存在的关系遵循相同错误边界。
  - `Package.diagnostics()` 按归档顺序汇总打开时已解析的所有 `.rels` 诊断（含孤儿），不加载业务 Part。
- **忠实属性与目标解析分离**：
  - `Relationship` 仅保留 XML 中的 4 个规范属性：`id`、`type`、`target`、`targetMode`（省略 `TargetMode` 属性时为 `undefined`，不自动填充 `'Internal'`）。
  - `Package.open` 打开归档时解析并校验全部 `.rels` 条目（含无对应业务 Part 的孤儿 `.rels`）；对每条非 `'External'` 关系按所属源端目录校验非空 `Target` 不会越过包根 `/`，非法路径立即抛出 `OpcError('INVALID_RELS')`。
  - 调用 `resolveRelTarget(id)` 返回内部关系的规范化 OPC 路径（外链返回 `undefined`）；调用 `resolveRel(id)` 进一步查找目标 `Part`。
- **按需 `xmlDocument()` 的只读快照**：`ContentTypes.xmlDocument()` 与 `Relationships.xmlDocument()` 内部持有原始字节的私有快照，首次调用时解析并缓存 `XmlDocument`，不受外部修改缓冲区影响。

## 5. 公开 API 契约

```ts
/** @public */
export interface OpenPackageOptions {
    /** 单条目与累计解压字节上限，默认 200 MiB。 */
    readonly maxUncompressedBytes?: number;
}

/** @public */
export function openPackage(bytes: Uint8Array, options?: OpenPackageOptions): Package;

/** @public */
export interface ContentTypeDefault {
    /** XML 原始 `Extension` 属性值（保留原始大小写）。 */
    readonly extension: string;
    readonly contentType: string;
}

/** @public */
export interface ContentTypeOverride {
    /** XML 原始 `PartName` 属性值（保留原始字符串）。 */
    readonly partName: string;
    readonly contentType: string;
}

/** @public */
export interface ContentTypes {
    readonly path: string;
    readonly defaults: readonly ContentTypeDefault[];
    readonly overrides: readonly ContentTypeOverride[];
    resolve(partPath: string): string | undefined;
    /** 首次调用时按需解析并缓存 `[Content_Types].xml` 的底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument;
}

/** @public */
export type RelationshipTargetMode = 'Internal' | 'External';

/** @public */
export interface Relationship {
    readonly id: string;
    readonly type: string;
    readonly target: string;
    /** XML 属性 `TargetMode`（省略时为 `undefined`）。 */
    readonly targetMode: RelationshipTargetMode | undefined;
}

/** @public */
export interface Relationships {
    readonly path: string;
    readonly relationships: readonly Relationship[];
    readonly diagnostics: readonly PartDiagnostic[];
    relationship(id: string): Relationship | undefined;
    /** 首次调用时按需解析并缓存该 `.rels` 文件的底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument;
}

/** @public */
export interface CoreProperties {
    readonly path: string;
    readonly rawPart: Part;
    readonly category: string | undefined;
    readonly contentStatus: string | undefined;
    readonly created: string | undefined;
    readonly creator: string | undefined;
    readonly description: string | undefined;
    readonly identifier: string | undefined;
    readonly keywords: string | undefined;
    readonly language: string | undefined;
    readonly lastModifiedBy: string | undefined;
    readonly lastPrinted: string | undefined;
    readonly modified: string | undefined;
    readonly revision: string | undefined;
    readonly subject: string | undefined;
    readonly title: string | undefined;
    readonly version: string | undefined;
    xmlDocument(): XmlDocument;
}

/** @public */
export class Package {
    static open(bytes: Uint8Array, options?: OpenPackageOptions): Package;

    /** ZIP 中的全部原始条目（含 `[Content_Types].xml` 与 `*.rels`）。 */
    entries(): readonly ZipEntry[];
    /** 按路径查找原始 ZIP 条目（带/不带前导 `/` 均可，ASCII 大小写不敏感）。 */
    entry(path: string): ZipEntry | undefined;

    /** 业务 Part 列表（分层视图：排除 `[Content_Types].xml` 与 `*.rels`）。 */
    parts(): readonly Part[];
    /** 按路径查找业务 Part（带/不带前导 `/` 均可，ASCII 大小写不敏感）。 */
    part(path: string): Part | undefined;

    /** 解析后的 `[Content_Types].xml`。 */
    contentTypes(): ContentTypes;
    /** 按需流式解析并缓存包级核心属性（`docProps/core.xml`；无 `core-properties` 关系时返回 `undefined`）。 */
    coreProperties(): CoreProperties | undefined;

    diagnostics(): readonly PartDiagnostic[];

    /** 返回归档内全部 `.rels` 文件的忠实模型（按归档顺序，含孤儿 `.rels`）。 */
    relationshipsParts(): readonly Relationships[];
    /** 按路径查找指定 `.rels` 文件（省略参数时返回包级根关系 `/_rels/.rels`）。 */
    relationshipsPart(relsPath?: string): Relationships | undefined;

    /** 包级根关系列表（来自 `/_rels/.rels`，缺失时为空数组）。 */
    relationships(): readonly Relationship[];
    relationship(id: string): Relationship | undefined;
    /** 解析包级根关系 `id` 指向的内部目标规范化路径（外链或不存在时返回 `undefined`）。 */
    resolveRelTarget(id: string): string | undefined;
    resolveRel(id: string): Part | undefined;
    /** 按完整关系类型 URI 筛选根关系目标（不传则返回全部可解析的内部目标 Part）。 */
    relatedParts(type?: string): Part[];
}

/** @public */
export class Part {
    readonly path: string;
    readonly rawEntryName: string;
    readonly contentType: string | undefined;

    /** 返回已解压的原始字节。 */
    bytes(): Uint8Array;
    /** 严格 UTF-8 解码为字符串（自动剥离 UTF-8 BOM 并缓存）。 */
    text(): string;

    /** 返回该 Part 对应的 `.rels` 模型（无 `.rels` 时为 `undefined`）。 */
    relationshipsPart(): Relationships | undefined;
    /** 该 Part 的出向关系列表（无 `.rels` 时为空数组）。 */
    relationships(): readonly Relationship[];
    relationship(id: string): Relationship | undefined;
    /** 解析关系 `id` 指向的内部目标规范化路径（外链或不存在时返回 `undefined`）。 */
    resolveRelTarget(id: string): string | undefined;
    resolveRel(id: string): Part | undefined;
    relatedParts(type?: string): Part[];
}

/** @public */
export interface ZipEntry {
    readonly rawName: string;
    readonly normalizedPath: string;
    readonly compressedSize: number;
    readonly uncompressedSize: number;
    readonly compressionMethod: number;
    bytes(): Uint8Array;
}
```

## 6. 错误边界（fail-fast）

除上述不完整关系声明外，以下错误均抛出带错误码的 `OpcError`：

| `OpcError.code` | 触发条件 |
| --- | --- |
| `NOT_A_ZIP` | 输入非有效 ZIP（找不到合法 EOCD） |
| `CORRUPT_ZIP` | ZIP 数据截断、结构损坏或 DEFLATE 解压失败 |
| `UNSUPPORTED_COMPRESSION` | 遇到非 `STORED(0)` / `DEFLATE(8)` 的压缩算法 |
| `SIZE_LIMIT_EXCEEDED` | 单条目或累计解压大小超过 `maxUncompressedBytes` |
| `INVALID_ZIP_PATH` | 条目名为空或包含 `..` 路径穿越 |
| `DUPLICATE_ZIP_ENTRY` | 规范化后出现重复 ZIP 条目 |
| `MISSING_CONTENT_TYPES` | 缺少 `/[Content_Types].xml` |
| `INVALID_CONTENT_TYPES` | `[Content_Types].xml` 非法 UTF-8、XML 畸形或根节点/属性/嵌套不合法 |
| `INVALID_RELS` | `.rels` 文件非法 UTF-8、XML 畸形、根节点或子元素非法、`Type` 缺失或为空、`TargetMode` 非法，或内部关系目标越过包根 `/` |
| `DUPLICATE_RELATIONSHIP_ID` | 同一 `.rels` 内出现重复的非空 `Id` |
| `INVALID_CORE_PROPERTIES` | `core-properties` 根关系多于一个、为 `External`、目标 Part 缺失，或 `core.xml` 畸形、出现重复/未知元素或非法日期 |
| `INVALID_UTF8` | 调用 `part.text()` 时内容不是合法 UTF-8 |

当 `.rels` 中的内部目标路径合法但指向不存在的 Part 时，打开 `Package` 不抛错：`relationship(id)` 返回该 `Relationship`，`resolveRelTarget(id)` 返回规范化路径，`resolveRel(id)` 返回 `undefined`，便于测试直接断言悬空引用。
