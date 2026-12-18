# `@ooxml-inspector/xml` 模块设计

`@ooxml-inspector/xml` 是全仓库唯一的只读 XML 读取底座，严格遵循 **W3C XML 1.0 与 XML Namespaces 1.0**，完全格式中立，不含任何 Office 命名空间、MCE 或业务文档概念。

整体架构位置见 [architecture.md](./architecture.md)，规范术语见 [CONTEXT.md](../../CONTEXT.md)。

## 1. 职责边界

### 负责范围（纯 W3C XML 1.0 + Namespaces）
- **严格解码与语法校验**：基于 `saxes`（`xmlns: true`、`position: true`、`defaultXMLVersion: '1.0'`、`forceXMLVersion: true`）解析 UTF-8 字符串或 `Uint8Array`（自动剥离前导 UTF-8 BOM），拦截非法 UTF-8、空文档、XML 1.1 声明与控制字符、未闭合标签、重复属性与未绑定前缀；语法报错时在 `XmlError.pos` 上提供 1-based `{ line, col }` 位置（换行后立即 EOF 时列号归一化为 `1`）。
- **零树同步流式游标（主路径）**：提供 `readXml` / `readXmlBytes` 与 `XmlReader`（StAX 风格拉取游标），通过分块向 `saxes` 喂入源码避免构建整棵 `XmlNode` 树与全量事件数组；上层直接用普通函数调用传递 `XmlReader` 完成子模块委托解析。
- **按需只读文档树（逃生舱）**：提供 `XmlDocument` 与 `XmlNode`，保留每个元素的本地名、命名空间 URI、原始前缀、非 `xmlns` 属性、直系文本、子节点顺序与精确字符区间（`range` / `rawStr()`），供 Part 级按需 `xmlDocument()` 与独立 XML 检查使用。

### 明确不做
- 不含任何 Office / OOXML 专用概念（无 Strict/Transitional 命名空间映射表、无 `mc:AlternateContent`、无 `extLst`）。
- 不提供节点修改、构造、写回或 XML fragment 局部重解析能力。

## 2. 流式游标机制与硬不变量

上层解析器普遍采用“顶层容器遍历 + 子模块函数处理”的结构（例如工作表按元素分发给 `dimension` / `cols` / `sheetData` / `mergeCells`，或样式表在 `<fonts>` 与 `<dxfs>` 中复用同一套 `<font>` 解析函数）。相比 Push 回调需要拆散状态和手写深度栈，拉取游标 `XmlReader` 直接借助调用栈实现天然的子模块委托：

1. **分块驱动与有界事件队列**：`XmlReader` 内部按固定大小切片（避开 UTF-16 代理对边界）按需向 `saxes` 喂入源码，仅缓冲当前切片产生的事件，消费完再喂下一片，避免整棵文档树或全量事件数组驻留内存。需要注意：单块喂入约束的是待消费事件队列的条数上限，而非绝对常数内存——连续超长文本/CDATA 节点仍会由 `saxes` 聚合为单次 `text` 事件，且解析器自身维护与元素嵌套深度成正比的命名空间与标签栈。
2. **`readRoot()`**：定位并返回文档根元素的 `XmlStartTag`。
3. **`readChildren(fn)`**：遍历当前已打开元素的全部直接子元素，对每个子元素调用 `fn(childTag)`：
   - 若 `fn` 内部调用了 `readChildren`、`readText`、`readSimpleText`、`collectText`、`skipElement`、`readNode` 或把 `reader` 传给子模块函数消费完该子元素，循环继续读取下一个兄弟元素；
   - 若 `fn` 未消费该子元素（如只读取属性后返回，或 `switch` 未命中该标签），`readChildren` 自动跳过该子元素的全部剩余内容直至其闭标签；
   - 若当前元素为自闭合标签（如 `<book id="2"/>`），`readChildren` 0 次迭代直接消费完该元素并返回。
4. **`readText()` / `readSimpleText()` / `collectText()` / `skipElement()` / `readNode()`**：
   - `readText()`：拼接当前元素的全部直系文本与 CDATA（跳过任意嵌套子元素，与 `XmlNode.text()` 语义一致），消费至当前元素闭标签并返回字符串。
   - `readSimpleText()` 适用于只允许文本的元素。遇到子元素仍读到当前元素的闭标签并返回 `undefined`，由上层判断是否报错。否则拼接文本与 CDATA，保留空白，忽略注释及处理指令。空内容返回空串。
   - `collectText()`：按文档顺序拼接当前元素的全部后代文本与 CDATA（与 `XmlNode.collectText()` 语义一致），消费至当前元素闭标签并返回字符串。
   - `skipElement()`：跳过当前元素的全部内容与后代，消费至当前元素闭标签。
   - `readNode()`：将当前已打开元素及其全部后代流式构建为独立的只读 `XmlNode` 子树，消费至其闭标签。返回节点 `parent` 为 `undefined`，保留继承的命名空间绑定，`range` 归一化为 `[0, length)`，`rawStr()` 返回精确原始 XML。为避免 V8 等引擎的 `SlicedString` 把整篇大 XML 文档留在堆中，子树源码切片与节点内字符串（名称、命名空间、前缀、属性、文本）均做独立拷贝脱离，而非直接持有父串 `.slice()`。

### 调用示例

```xml
<library>
  <book id="1">
    <title>Clean Architecture</title>
    <meta><ignored/></meta>
  </book>
  <book id="2"/>
</library>
```

顶层只做分发，子元素处理直接拆成独立函数，通过传入 `r: XmlReader` 完成委托：

```ts
function readBook(r: XmlReader, id: string): Book {
    let title = '';
    r.readChildren((tag) => {
        if (tag.name === 'title') {
            title = r.readText();
        }
        // 未处理的 <meta><ignored/></meta> 由 readChildren 自动跳过
    });
    return { id, title };
}

const books: Book[] = [];
readXml(xml, (r) => {
    const root = r.readRoot();
    if (root.name !== 'library') {
        throw new Error(`Unexpected root <${root.name}>`);
    }
    r.readChildren((tag) => {
        if (tag.name === 'book') {
            books.push(readBook(r, tag.attr('id') ?? ''));
        }
    });
});
```

### 硬不变量与边界约束
- **调用顺序与重入约束**：`readRoot()` 仅可在 `readXml` 回调起始处调用一次；`readChildren` / `readText` / `readSimpleText` / `collectText` / `skipElement` / `readNode` 仅在处于已打开且未消费元素上有效，同一子元素消费完毕后重复调用会立即抛出 `Error`（避免越界消费父元素）。
- **事件顺序与尾部完整校验**：同一分块内先于语法错误产生的合法标签会按顺序先交付给调用方，仅在待消费事件排空后才抛出该语法错误，确保业务校验与语法错误的优先级不随分块大小变化。当 `readXml` / `readXmlBytes` 回调正常返回时，底层自动排空剩余文档并调用 `saxes.close()`，确保未读取或被跳过区域的语法错误仍抛出 `XmlError('MALFORMED_XML')`。
- **业务异常透出**：回调函数内抛出的业务错误（如 `OpcError` / `XlsxError`）立即中断解析并原样透出，不包装为 `XmlError`。
- **标签视图稳定性**：每次开始标签事件生成独立的只读 `XmlStartTag` 实例，嵌套调用 `readChildren()` 返回后外层 `tag` 仍保持自身属性与字段不变。

## 3. 公开 API 契约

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
export interface XmlStartTag {
    /** 不含前缀的元素本地名。 */
    readonly name: string;
    /** 元素绑定的命名空间 URI，无命名空间时为 `undefined`。 */
    readonly namespace: string | undefined;
    /** 源码中的原始前缀（无前缀时为 `undefined`）。 */
    readonly prefix: string | undefined;
    /** 是否为自闭合标签（如 `<a/>`）。 */
    readonly isSelfClosing: boolean;
    /**
     * 按本地名读取非 `xmlns` 属性值（零数组分配）：
     * - 未传 `namespaceUri` 时匹配无命名空间属性；
     * - 传入 `namespaceUri`（传 `''` 表示显式无命名空间）时精确匹配该命名空间 URI 与本地名。
     */
    attr(localName: string, namespaceUri?: string): string | undefined;
    /** 按需构造并返回全部非 `xmlns` / `xmlns:*` 声明属性。 */
    attrs(): readonly XmlAttr[];
    /**
     * 按前缀解析当前元素作用域内的命名空间 URI（含从祖先继承与内置 `xml`/`xmlns` 前缀）：
     * - 传入 `''` 查询当前默认命名空间（`xmlns="..."`，被 `xmlns=""` 取消绑定时返回 `undefined`）；
     * - 前缀未绑定时返回 `undefined`。
     */
    resolveNamespace(prefix: string): string | undefined;
}

/** @public */
export interface XmlReader {
    /** 读取并定位到文档根元素（每个文档仅调用一次）。 */
    readRoot(): XmlStartTag;
    /** 遍历当前元素的直接子元素；回调未消费的子元素会自动跳过至其闭标签。 */
    readChildren(fn: (tag: XmlStartTag) => void): void;
    /** 读取当前元素的直系文本与 CDATA（跳过嵌套子元素），并消费至其闭标签。 */
    readText(): string;
    /** 消费至当前元素闭标签。含子元素时返回 `undefined`，否则返回文本与 CDATA，空内容返回空串。 */
    readSimpleText(): string | undefined;
    /** 按文档顺序读取当前元素的全部后代文本与 CDATA，并消费至其闭标签。 */
    collectText(): string;
    /** 跳过当前元素的全部内容与后代，消费至其闭标签。 */
    skipElement(): void;
    /** 将当前元素及其全部后代流式构建为独立 `XmlNode` 子树（独立拷贝源码切片与节点字符串，脱离大文档引用），并消费至其闭标签。 */
    readNode(): XmlNode;
}

/** 同步流式读取 XML 字符串（自动剥离前导 UTF-8 BOM）。 @public */
export function readXml<T>(rawSource: string, fn: (reader: XmlReader) => T): T;
/** 按严格 UTF-8 解码字节流并同步流式读取。 @public */
export function readXmlBytes<T>(bytes: Uint8Array, fn: (reader: XmlReader) => T): T;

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

    /** 原始 XML 源码切片（零重新序列化）。 */
    rawStr(): string;
    /** 无循环引用的纯数据 JSON 视图（省略 `parent` 回指，安全支持 `JSON.stringify`）。 */
    toJSON(): {
        readonly name: string;
        readonly namespace: string | undefined;
        readonly prefix: string | undefined;
        readonly range: CharRange;
        readonly attrs: readonly XmlAttr[];
        readonly text: string;
        readonly children: readonly XmlNode[];
        readonly raw: string;
    };
    /** 全部非 `xmlns` / `xmlns:*` 声明属性。 */
    attrs(): readonly XmlAttr[];
    /** 按本地名及可选命名空间读取属性值。 */
    attr(localName: string, namespaceUri?: string): string | undefined;
    /** 按前缀解析当前元素作用域内的命名空间 URI（传入 `''` 查询默认命名空间）。 */
    resolveNamespace(prefix: string): string | undefined;

    /** 拼接直系文本与 CDATA 子节点（保留空白）。 */
    text(): string;
    /** 按文档顺序收集全部后代文本。 */
    collectText(): string;

    /** 全部直系子元素。 */
    children(): XmlNode[];
    /** 按文档顺序零分配遍历全部直系子元素。 */
    forEachChild(fn: (child: XmlNode) => void): void;
    /** 查找首个/全部匹配直系子元素。 */
    child(localName: string, namespaceUri?: string): XmlNode | undefined;
    childrenNamed(localName: string, namespaceUri?: string): XmlNode[];

    /** 按文档顺序查找后代元素（不含自身）。 */
    descendants(localName?: string, namespaceUri?: string): XmlNode[];
    findFirst(localName: string, namespaceUri?: string): XmlNode | undefined;
}
```

## 4. 内部模块划分

共 5 个源文件：

| 文件 | 职责 | 外部依赖 |
| --- | --- | --- |
| `src/errors.ts` | `XmlError`、`XmlErrorCode`、`TextPos`、`CharRange` | 无 |
| `src/decode.ts` | 严格 UTF-8 解码、前导 BOM 剥离与空白文档判定 | 无 |
| `src/reader.ts` | 基于 `saxes` 分块驱动的同步流式游标（`readXml`、`readXmlBytes`、`XmlReader`） | `saxes` |
| `src/document.ts` | 基于 `saxes` 的 `XmlDocument`、`XmlNode`、`XmlAttr` 实现 | `saxes` |
| `src/index.ts` | 最小公开导出面（全部 `@public`） | 内部模块 |
