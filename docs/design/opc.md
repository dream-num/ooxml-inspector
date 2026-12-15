# `@ooxml-inspector/opc` 模块设计

`@ooxml-inspector/opc` 是严格遵循 **ECMA-376 Part 2（Open Packaging Conventions，OPC）** 的只读容器包，完全格式中立，可用于 `.xlsx`、`.docx`、`.pptx` 以及任意标准 OPC 包（如 `.3mf`、`.nupkg`）。

整体架构位置见 [architecture.md](./architecture.md)，规范术语见 [CONTEXT.md](../../CONTEXT.md)。

## 1. 职责边界

### 负责范围（纯 ECMA-376 Part 2）
- **ZIP 解包与安全检查**：打开时通过 `fflate.unzipSync` 同步解包入内存，在解压前拦截路径穿越、重复条目、不支持的压缩算法与体积超限。
- **OPC Part 寻址与路径规范化**：统一前导 `/` 的 POSIX 路径、消解 `.` 与 `..`、按 ASCII 大小写不敏感匹配。
- **`[Content_Types].xml` 解析**：解析 `<Default>` 与 `<Override>`，按 Override 优先于 Default 的规则推导每个 `Part` 的 `contentType`。
- **`.rels` 关系图解析**：解析包级根关系 `/_rels/.rels` 与各 Part 关系 `/<dir>/_rels/<name>.rels`，将内部相对/绝对 `Target` 解析为规范化 Part 路径。
- **原始内容读取**：提供 `Part.bytes()` 与 `Part.text()`，以及面向底层 ZIP 条目的 `Package.entries()` / `Package.entry(path)`。

### 明确不做（交由 `@ooxml-inspector/xml` 或上层格式包）
- 不重复封装底层 XML 解析器：本包通过 `@ooxml-inspector/xml` 读取 `[Content_Types].xml` 与 `*.rels`，并在 `ContentTypes` 与 `Relationship` 上透传 `rawXml`。
- 不含任何 Office 概念：无 SpreadsheetML/WordprocessingML/PresentationML/`x14` 命名空间、无 `mc:AlternateContent`（Part 3 MCE）、无 `extLst`、无 `officeDocument()` 入口假设、无 Strict/Transitional 关系 URI 归一化（`Relationship.type` 保留 `.rels` 中的原始 URI）。
- 不识别或解密加密 OLE 复合文档（非 ZIP 容器统一归为 `NOT_A_ZIP`）。

## 2. 分层视图模型

OPC 规范将 ZIP 内的文件分为三类角色：`[Content_Types].xml`（包级清单，本身不属于 Part）、`*.rels`（关系元数据）与业务 `Part`（节点资源）。本包对外提供**分层视图**：

- **`Package.entries()` / `Package.entry(path)`**：访问 ZIP 内的全部原始条目（包含 `[Content_Types].xml` 与 `*.rels`）。
- **`Package.parts()` / `Package.part(path)`**：仅返回业务 `Part`（排除 `[Content_Types].xml` 与 `*.rels`）。
- **`Package.contentTypes()`**：返回解析后的 `[Content_Types].xml` 映射。
- **`Package.relationships()` / `Part.relationships()`**：返回解析后的 `Relationship` 边并提供跳转方法。

```mermaid
flowchart LR
    Bytes["Uint8Array (OPC ZIP 字节)"] --> Zip["zip.ts: ZIP 安全解包与条目索引"]
    Zip --> Path["path.ts: OPC 路径规范化与相对目标解析"]
    Zip --> CT["content-types.ts: 解析 [Content_Types].xml"]
    Zip --> Rels["relationships.ts: 解析 .rels 关系图"]
    Path --> Pkg["package.ts: Package 与 Part 装配"]
    CT --> Pkg
    Rels --> Pkg
```

## 3. 内部模块划分

| 模块 | 职责 | 外部依赖 |
| --- | --- | --- |
| `src/errors.ts` | `OpcError` 及错误码定义 | 无 |
| `src/path.ts` | OPC Part 路径规范化、合法性检查、`.rels` 路径推导、相对/绝对 `Target` 解析 | 无 |
| `src/zip.ts` | 通过 `fflate.unzipSync` 及其 `filter` 回调同步解包入内存，跳过目录占位项并拦截重复条目、路径穿越、非法压缩方式与体积超限 | `fflate` |
| `src/content-types.ts` | 解析 `[Content_Types].xml` 的 `<Default>` 与 `<Override>` | `@ooxml-inspector/xml` |
| `src/relationships.ts` | 解析 `.rels` 的 `<Relationship>` 列表并解算 `resolvedTarget` | `@ooxml-inspector/xml` |
| `src/package.ts` | 装配 `Package`、`Part` 与对外入口 `openPackage` | 内部模块 |

## 4. 核心机制

### 4.1 ZIP 安全解包（`src/zip.ts`）
打开包时使用 `fflate.unzipSync` 将文件条目同步解压到内存，并通过 `filter` 回调在解压每个条目前先做前置校验：
- **跳过目录占位项**：忽略以 `/` 或 `\` 结尾的空目录条目。
- **拦截重复条目**：按规范化后的 ASCII 小写路径去重检测，发现重复条目立即抛出 `OpcError('DUPLICATE_ZIP_ENTRY')`，避免普通对象 map 静默覆盖。
- **体积与路径保护**：拒绝空路径或 `..` 路径穿越；仅允许 `STORED(0)` 与 `DEFLATE(8)`；解压前后均校验单条目与累计字节数不超过 `maxUncompressedBytes`（默认 200 MiB）。
- **后续演进余地**：解压细节完全隔离在 `src/zip.ts` 内；若未来出现几十 MB 大图或百 MB 级工作簿的内存压力，可在不改动对外 `Package`/`Part` API 的前提下将内部替换为按需懒解压。

### 4.2 OPC 路径与大小写规则（`src/path.ts`）
- **规范化**：统一为前导 `/`、使用 `/` 分隔、消解 `.` 与 `..` 的形式（如 `/xl/worksheets/sheet1.xml`）；对象同时保留 `rawEntryName` 记录 ZIP 原始条目名。
- **ASCII 大小写不敏感查找**：`pkg.part(path)`、`pkg.entry(path)` 与 `contentTypes.resolve(path)` 均按 ASCII 大小写不敏感匹配，且同时接受带或不带前导 `/` 的入参；`part.path` 保持原始大小写。
- **`.rels` 路径推导**：包根关系固定为 `/_rels/.rels`；任意 Part `/a/b/foo.xml` 的关系文件固定为 `/a/b/_rels/foo.xml.rels`。

### 4.3 `[Content_Types].xml` 与 `.rels`（`src/content-types.ts`、`src/relationships.ts`）
- **`[Content_Types].xml`**：仅接受命名空间 `http://schemas.openxmlformats.org/package/2006/content-types` 的 `<Types>` 根元素；查询时 `<Override PartName="...">` 优先于 `<Default Extension="...">`。
- **`.rels`**：仅接受命名空间 `http://schemas.openxmlformats.org/package/2006/relationships` 的 `<Relationships>` 根元素；同一 `.rels` 内出现重复 `Id` 时抛出 `OpcError('DUPLICATE_RELATIONSHIP_ID')`。
- **关系目标与类型**：
  - `TargetMode="External"` 时 `targetMode = 'External'`、`resolvedTarget = undefined`；否则为 `'Internal'`，按所属目录消解相对路径或保留根绝对路径。
  - `Relationship.type` 原样保留 XML 中的完整 URI；`relatedParts(type)` 按精确 URI 筛选（省略参数时返回全部可解析的内部关联 Part）。

## 5. 公开 API 契约

```ts
export interface OpenPackageOptions {
  /** 单条目与累计解压字节上限，默认 200 MiB */
  readonly maxUncompressedBytes?: number;
}

export function openPackage(bytes: Uint8Array, options?: OpenPackageOptions): Package;

export class Package {
  static open(bytes: Uint8Array, options?: OpenPackageOptions): Package;

  /** ZIP 中的全部原始条目（含 [Content_Types].xml 与 *.rels） */
  entries(): readonly ZipEntry[];
  /** 按路径查找原始 ZIP 条目（带/不带前导 / 均可，ASCII 大小写不敏感） */
  entry(path: string): ZipEntry | undefined;

  /** 业务 Part 列表（分层视图：排除 [Content_Types].xml 与 *.rels） */
  parts(): readonly Part[];
  /** 按路径查找业务 Part（带/不带前导 / 均可，ASCII 大小写不敏感） */
  part(path: string): Part | undefined;

  /** 解析后的 [Content_Types].xml */
  contentTypes(): ContentTypes;

  /** 包级根关系（来自 /_rels/.rels） */
  relationships(): readonly Relationship[];
  relationship(id: string): Relationship | undefined;
  resolveRel(id: string): Part | undefined;
  /** 按完整关系类型 URI 筛选根关系目标（不传则返回全部可解析的内部目标 Part） */
  relatedParts(type?: string): Part[];
}

export class Part {
  readonly path: string;
  readonly rawEntryName: string;
  readonly contentType: string | undefined;

  /** 返回已解压的原始字节 */
  bytes(): Uint8Array;
  /** 严格 UTF-8 解码为字符串（自动剥离 UTF-8 BOM 并缓存） */
  text(): string;

  /** 该 Part 的出向关系（来自 <dir>/_rels/<name>.rels） */
  relationships(): readonly Relationship[];
  relationship(id: string): Relationship | undefined;
  resolveRel(id: string): Part | undefined;
  relatedParts(type?: string): Part[];
}

export interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly targetMode: 'Internal' | 'External';
  readonly resolvedTarget: string | undefined;
  readonly rawXml: XmlNode;
}

export interface ContentTypes {
  readonly defaults: ReadonlyMap<string, string>;
  readonly overrides: ReadonlyMap<string, string>;
  resolve(partPath: string): string | undefined;
  readonly rawXml: XmlDocument;
}

export interface ZipEntry {
  readonly rawName: string;
  readonly normalizedPath: string;
  readonly compressedSize: number;
  readonly uncompressedSize: number;
  readonly compressionMethod: number;
  bytes(): Uint8Array;
}
```

## 6. 错误边界（第一阶段 fail-fast）

第一阶段不做容错恢复，遇到无效输入统一抛出带错误码的 `OpcError`：

| `OpcError.code` | 触发条件 |
| --- | --- |
| `NOT_A_ZIP` | 输入非有效 ZIP（找不到合法 EOCD） |
| `CORRUPT_ZIP` | ZIP 数据截断、结构损坏或 DEFLATE 解压失败 |
| `UNSUPPORTED_COMPRESSION` | 遇到非 `STORED(0)` / `DEFLATE(8)` 的压缩算法 |
| `SIZE_LIMIT_EXCEEDED` | 单条目或累计解压大小超过 `maxUncompressedBytes` |
| `INVALID_ZIP_PATH` | 条目名为空或包含 `..` 路径穿越 |
| `DUPLICATE_ZIP_ENTRY` | 规范化后出现重复 ZIP 条目 |
| `MISSING_CONTENT_TYPES` | 缺少 `/[Content_Types].xml` |
| `INVALID_CONTENT_TYPES` | `[Content_Types].xml` 非法 UTF-8、XML 畸形或根节点/属性不合法 |
| `INVALID_RELS` | `.rels` 文件非法 UTF-8、XML 畸形或根节点/属性不合法 |
| `DUPLICATE_RELATIONSHIP_ID` | 同一 `.rels` 内出现重复 `Id` |
| `INVALID_UTF8` | 调用 `part.text()` 时内容不是合法 UTF-8 |

当 `.rels` 中的内部目标指向不存在的 Part 时，打开 `Package` 不抛错：`relationship(id)` 仍返回该 `Relationship`，`resolveRel(id)` 返回 `undefined`，便于测试直接断言悬空引用。

## 7. 实现与 Review 顺序

按依赖自底向上分 4 步实现，每步配齐自构造单元测试后停下 review：

1. **`src/errors.ts` + `src/path.ts`**：错误类型、OPC 路径规范化与相对目标解析。
2. **`src/zip.ts`**：基于 `fflate.unzipSync` 的安全解包、`filter` 前置校验与异常边界测试。
3. **`src/content-types.ts` + `src/relationships.ts`**：`[Content_Types].xml` 与 `.rels` 解析。
4. **`src/package.ts`**：`Package` & `Part` 装配与完整合成 OPC 包测试。
