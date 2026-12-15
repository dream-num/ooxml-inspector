# `@ooxml-inspector/xml` 模块设计

`@ooxml-inspector/xml` 是全仓库唯一的只读 XML 读取底座，严格遵循 **W3C XML 1.0 与 XML Namespaces 1.0**，完全格式中立，不含任何 Office 命名空间、MCE 或业务文档概念。

整体架构位置见 [architecture.md](./architecture.md)，规范术语见 [CONTEXT.md](../../CONTEXT.md)。

## 1. 职责边界

### 负责范围（纯 W3C XML 1.0 + Namespaces）
- **严格解析**：基于 `saxes`（`xmlns: true`、`position: true`）解析 UTF-8 字符串或 `Uint8Array`（自动剥离 UTF-8 BOM），拦截非法 UTF-8、未闭合标签、重复属性与未绑定前缀。
- **只读文档树**：构建 `XmlDocument` 与 `XmlNode`，保留每个元素的本地名、命名空间 URI、原始前缀、非 `xmlns` 属性、直系文本、子节点顺序与精确字符区间（`range` / `rawStr()`）；解析语法报错时在 `XmlError.pos` 上提供 1-based `{ line, col }` 位置。
- **命名空间感知查询**：提供直系子元素遍历与查找（`forEachChild`、`children`、`child`、`childrenNamed`）、后代遍历（`descendants`、`findFirst`）与属性查找（`attr`）。

### 明确不做
- 不含任何 Office / OOXML 专用概念（无 Strict/Transitional 命名空间映射表、无 `mc:AlternateContent`、无 `extLst`）。
- 不提供节点修改、构造或重新序列化能力。

## 2. 公开 API 契约

```ts
/** @public */
export interface TextPos {
    readonly line: number;
    readonly col: number;
}

/** @public */
export interface CharRange {
    readonly start: number;
    readonly end: number;
}

/** @public */
export interface XmlAttr {
    readonly name: string;
    readonly namespace: string | undefined;
    readonly prefix: string | undefined;
    readonly value: string;
}

/** @public */
export type XmlErrorCode = 'INVALID_UTF8' | 'MALFORMED_XML' | 'EMPTY_DOCUMENT';

/** @public */
export class XmlError extends Error {
    readonly code: XmlErrorCode;
    readonly pos: TextPos | undefined;
}

/** @public */
export class XmlDocument {
    readonly source: string;
    readonly root: XmlNode;

    static parse(rawSource: string): XmlDocument;
    static parseBytes(bytes: Uint8Array): XmlDocument;

    descendants(localName?: string, namespaceUri?: string): XmlNode[];
    findFirst(localName: string, namespaceUri?: string): XmlNode | undefined;
}

/** @public */
export class XmlNode {
    readonly name: string;
    readonly namespace: string | undefined;
    readonly prefix: string | undefined;
    readonly range: CharRange;
    readonly parent: XmlNode | undefined;

    /** 原始 XML 源码切片（零重新序列化） */
    rawStr(): string;
    /** 全部非 xmlns:* 声明属性 */
    attrs(): readonly XmlAttr[];
    /**
     * 读取属性值：
     * - 未传 `namespaceUri` 时匹配无命名空间属性；
     * - 传入 `namespaceUri` 时精确匹配该命名空间 URI 与本地名。
     */
    attr(localName: string, namespaceUri?: string): string | undefined;

    /** 拼接直系文本与 CDATA 子节点（保留空白） */
    text(): string;
    /** 按文档顺序收集全部后代文本 */
    collectText(): string;

    /** 全部直系子元素 */
    children(): XmlNode[];
    /** 按文档顺序零分配遍历全部直系子元素 */
    forEachChild(fn: (child: XmlNode) => void): void;
    /**
     * 查找首个/全部匹配直系子元素：
     * - 未传 `namespaceUri` 时按本地名匹配任意命名空间；
     * - 传入 `namespaceUri`（传 `''` 表示显式无命名空间）时精确匹配命名空间与本地名。
     */
    child(localName: string, namespaceUri?: string): XmlNode | undefined;
    childrenNamed(localName: string, namespaceUri?: string): XmlNode[];

    /** 按文档顺序查找后代元素（不含自身） */
    descendants(localName?: string, namespaceUri?: string): XmlNode[];
    findFirst(localName: string, namespaceUri?: string): XmlNode | undefined;
}
```

## 3. 内部模块划分

包内保持极简，仅 3 个源文件：

| 文件 | 职责 | 外部依赖 |
| --- | --- | --- |
| `src/errors.ts` | `XmlError`、`XmlErrorCode`、`TextPos`、`CharRange` | 无 |
| `src/document.ts` | 基于 `saxes` 的 `XmlDocument`、`XmlNode`、`XmlAttr` 实现 | `saxes` |
| `src/index.ts` | 最小公开导出面（全部 `@public`） | 内部模块 |
