import { SaxesParser } from 'saxes';
import type { SaxesAttributeNS, SaxesTagNS } from 'saxes';

import { decodeXmlBytes, normalizeXmlSource } from './decode.js';
import { ROOT_NS_SCOPE, XmlNode, extendNsScope, lookupNsScope } from './document.js';
import type { XmlAttr, XmlNsScope } from './document.js';
import { XmlError } from './errors.js';

const XMLNS_URI = 'http://www.w3.org/2000/xmlns/';
const DEFAULT_CHUNK_SIZE = 16384;
const EMPTY_ATTRS: readonly XmlAttr[] = [];
const TEXT_ENCODER = new TextEncoder();
// 复制文本和属性值时，开头的 U+FEFF 属于内容，不能作为文档 BOM 剥离。
const TEXT_DECODER = new TextDecoder('utf-8', { ignoreBOM: true });

/**
 * 复制字符串使其脱离 V8 等引擎的 `SlicedString` 父串引用，防止保留小型子树时把整篇大 XML 文档留在堆中。
 */
function detachString(value: string): string {
    return value.length === 0 ? '' : TEXT_DECODER.decode(TEXT_ENCODER.encode(value));
}

function detachOptionalString(value: string | undefined): string | undefined {
    return value === undefined ? undefined : detachString(value);
}

function detachAttrs(attrs: readonly XmlAttr[]): readonly XmlAttr[] {
    if (attrs.length === 0) {
        return EMPTY_ATTRS;
    }
    return attrs.map((a) => ({
        name: detachString(a.name),
        namespace: detachOptionalString(a.namespace),
        prefix: detachOptionalString(a.prefix),
        value: detachString(a.value),
    }));
}

function detachNsScopeRoot(scope: XmlNsScope): XmlNsScope {
    let detached: Record<string, string> | undefined;
    for (const prefix in scope) {
        if (prefix === 'xml' || prefix === 'xmlns') {
            continue;
        }
        const uri = scope[prefix];
        if (uri === undefined || uri === '') {
            continue;
        }
        if (detached === undefined) {
            detached = Object.create(ROOT_NS_SCOPE) as Record<string, string>;
        }
        detached[detachString(prefix)] = detachString(uri);
    }
    return detached ?? ROOT_NS_SCOPE;
}

function extendDetachedNsScope(
    parent: XmlNsScope,
    ownNs: Readonly<Record<string, string>>,
): XmlNsScope {
    let next: Record<string, string> | undefined;
    for (const prefix in ownNs) {
        const uri = ownNs[prefix];
        if (uri === undefined) {
            continue;
        }
        if (next === undefined) {
            next = Object.create(parent) as Record<string, string>;
        }
        next[detachString(prefix)] = detachString(uri);
    }
    return next ?? parent;
}

const EVENT_OPEN = 0;
const EVENT_TEXT = 1;
const EVENT_CLOSE = 2;

type StreamEvent = StartTagView | TextEvent | CloseEvent;

/**
 * 流式读取到的单个开始标签只读视图（仅在当次回调或下一次游标推进前有效）。
 * @public
 */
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

/**
 * 同步流式 XML 拉取游标，通过分块向 `saxes` 喂入源码实现零 `XmlNode` 树分配解析。
 * @public
 */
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
    /**
     * 将当前元素及其完整子树构建为独立只读 `XmlNode`，并消费至其闭标签。
     * - 完整保留从祖先继承并解析后的命名空间 URI；
     * - 底层仅切片保留当前元素这一段源码（支持精确 `rawStr()`，不持有整篇文档源码）。
     */
    readNode(): XmlNode;
    /** 跳过当前元素的全部内容与后代，消费至其闭标签。 */
    skipElement(): void;
}

interface TextEvent {
    readonly kind: typeof EVENT_TEXT;
    readonly text: string;
}

interface CloseEvent {
    readonly kind: typeof EVENT_CLOSE;
    readonly endOffset: number;
}

class StartTagView implements XmlStartTag {
    readonly kind = EVENT_OPEN;
    readonly name: string;
    readonly namespace: string | undefined;
    readonly prefix: string | undefined;
    readonly isSelfClosing: boolean;
    readonly startOffset: number;
    readonly nsScope: XmlNsScope;
    readonly ownNs: Readonly<Record<string, string>>;
    private readonly rawAttrs: Record<string, SaxesAttributeNS>;

    constructor(
        name: string,
        namespace: string | undefined,
        prefix: string | undefined,
        isSelfClosing: boolean,
        startOffset: number,
        rawAttrs: Record<string, SaxesAttributeNS>,
        nsScope: XmlNsScope,
        ownNs: Readonly<Record<string, string>>,
    ) {
        this.name = name;
        this.namespace = namespace;
        this.prefix = prefix;
        this.isSelfClosing = isSelfClosing;
        this.startOffset = startOffset;
        this.rawAttrs = rawAttrs;
        this.nsScope = nsScope;
        this.ownNs = ownNs;
    }

    attr(localName: string, namespaceUri?: string): string | undefined {
        const rawAttrs = this.rawAttrs;
        if (namespaceUri === undefined || namespaceUri === '') {
            if (!Object.hasOwn(rawAttrs, localName)) {
                return undefined;
            }
            const rawAttr = rawAttrs[localName];
            return rawAttr !== undefined && rawAttr.uri === '' ? rawAttr.value : undefined;
        }
        for (const key in rawAttrs) {
            if (!Object.hasOwn(rawAttrs, key)) {
                continue;
            }
            const rawAttr = rawAttrs[key];
            if (
                rawAttr !== undefined &&
                rawAttr.uri !== XMLNS_URI &&
                rawAttr.local === localName &&
                rawAttr.uri === namespaceUri
            ) {
                return rawAttr.value;
            }
        }
        return undefined;
    }

    attrs(): readonly XmlAttr[] {
        const rawAttrs = this.rawAttrs;
        const out: XmlAttr[] = [];
        for (const key in rawAttrs) {
            if (!Object.hasOwn(rawAttrs, key)) {
                continue;
            }
            const rawAttr = rawAttrs[key];
            if (rawAttr === undefined || rawAttr.uri === XMLNS_URI) {
                continue;
            }
            out.push({
                name: rawAttr.local,
                namespace: rawAttr.uri !== '' ? rawAttr.uri : undefined,
                prefix: rawAttr.prefix !== '' ? rawAttr.prefix : undefined,
                value: rawAttr.value,
            });
        }
        return out;
    }

    resolveNamespace(prefix: string): string | undefined {
        return lookupNsScope(this.nsScope, prefix);
    }
}

class ChunkedXmlReader implements XmlReader {
    private readonly source: string;
    private readonly chunkSize: number;
    private readonly parser: SaxesParser<{ xmlns: true; position: true }>;
    private readonly events: StreamEvent[] = [];
    private readonly startOffsetStack: number[] = [];
    private readonly nsScopeStack: XmlNsScope[] = [ROOT_NS_SCOPE];
    private head = 0;
    private cursor = 0;
    private closed = false;
    private parseError: XmlError | undefined;
    private sawRoot = false;
    private rootRead = false;
    private finished = false;
    private depth = 0;
    private minDepth = 0;
    private activeTag: StartTagView | undefined;

    constructor(source: string, chunkSize: number) {
        this.source = source;
        this.chunkSize = chunkSize;
        this.parser = new SaxesParser({
            xmlns: true,
            position: true,
            defaultXMLVersion: '1.0',
            forceXMLVersion: true,
        });

        this.parser.on('error', (err) => {
            if (this.parseError === undefined) {
                this.parseError = new XmlError('MALFORMED_XML', err.message, {
                    line: Math.max(1, this.parser.line),
                    col: Math.max(1, this.parser.column),
                });
            }
        });

        this.parser.on('xmldecl', (decl) => {
            if (this.parseError === undefined && decl.version !== '1.0') {
                this.parseError = new XmlError(
                    'MALFORMED_XML',
                    `Unsupported XML version ${JSON.stringify(decl.version)}; only XML 1.0 is supported`,
                    {
                        line: Math.max(1, this.parser.line),
                        col: Math.max(1, this.parser.column),
                    },
                );
            }
        });

        this.parser.on('opentagstart', () => {
            if (this.parseError !== undefined) {
                return;
            }
            const openIdx = this.source.lastIndexOf('<', this.parser.position - 1);
            this.startOffsetStack.push(openIdx >= 0 ? openIdx : 0);
        });

        this.parser.on('opentag', (tag: SaxesTagNS) => {
            if (this.parseError !== undefined) {
                return;
            }
            this.sawRoot = true;
            const startOffset = this.startOffsetStack.pop() ?? 0;
            const parentNsScope = this.nsScopeStack[this.nsScopeStack.length - 1] ?? ROOT_NS_SCOPE;
            const nsScope = extendNsScope(parentNsScope, tag.ns);
            this.nsScopeStack.push(nsScope);
            this.events.push(
                new StartTagView(
                    tag.local,
                    tag.uri !== '' ? tag.uri : undefined,
                    tag.prefix !== '' ? tag.prefix : undefined,
                    tag.isSelfClosing,
                    startOffset,
                    tag.attributes as Record<string, SaxesAttributeNS>,
                    nsScope,
                    tag.ns,
                ),
            );
        });

        this.parser.on('text', (text) => {
            if (this.parseError !== undefined || text.length === 0) {
                return;
            }
            this.events.push({ kind: EVENT_TEXT, text });
        });

        this.parser.on('cdata', (text) => {
            if (this.parseError !== undefined || text.length === 0) {
                return;
            }
            this.events.push({ kind: EVENT_TEXT, text });
        });

        this.parser.on('closetag', () => {
            if (this.parseError !== undefined) {
                return;
            }
            this.nsScopeStack.pop();
            this.events.push({ kind: EVENT_CLOSE, endOffset: this.parser.position });
        });
    }

    readRoot(): XmlStartTag {
        if (this.finished) {
            throw new Error('XmlReader cannot be used after readXml() has completed');
        }
        if (this.rootRead) {
            throw new Error('readRoot() can only be called once per XML document');
        }
        this.rootRead = true;

        while (true) {
            const ev = this.nextEvent();
            if (ev === undefined) {
                throw new XmlError('EMPTY_DOCUMENT', 'XML document has no root element');
            }
            if (ev.kind === EVENT_OPEN) {
                this.depth = 1;
                this.activeTag = ev;
                return ev;
            }
        }
    }

    readChildren(fn: (tag: XmlStartTag) => void): void {
        this.assertActiveElement('readChildren');
        this.activeTag = undefined;
        const parentDepth = this.depth;
        const childDepth = parentDepth + 1;
        const targetDepth = parentDepth - 1;

        while (true) {
            const ev = this.nextEvent();
            if (ev === undefined) {
                throw new XmlError('MALFORMED_XML', 'Unexpected end of XML document');
            }
            if (ev.kind === EVENT_CLOSE) {
                this.depth -= 1;
                if (this.depth === targetDepth) {
                    return;
                }
                continue;
            }
            if (ev.kind === EVENT_OPEN) {
                this.depth += 1;
                const prevMinDepth = this.minDepth;
                this.minDepth = parentDepth;
                this.activeTag = ev;
                try {
                    fn(ev);
                } finally {
                    this.minDepth = prevMinDepth;
                    this.activeTag = undefined;
                }
                if (this.depth >= childDepth) {
                    this.skipToDepth(parentDepth);
                }
            }
        }
    }

    readText(): string {
        return this.consumeText('readText');
    }

    readSimpleText(): string | undefined {
        return this.consumeText('readSimpleText');
    }

    collectText(): string {
        return this.consumeText('collectText');
    }

    private consumeText(method: 'readText' | 'collectText'): string;
    private consumeText(method: 'readSimpleText'): string | undefined;
    private consumeText(method: 'readText' | 'readSimpleText' | 'collectText'): string | undefined {
        this.assertActiveElement(method);
        this.activeTag = undefined;
        const elementDepth = this.depth;
        let out: string | undefined = '';

        while (true) {
            const ev = this.nextEvent();
            if (ev === undefined) {
                throw new XmlError('MALFORMED_XML', 'Unexpected end of XML document');
            }
            if (ev.kind === EVENT_TEXT) {
                if (
                    out !== undefined &&
                    (this.depth === elementDepth || method === 'collectText')
                ) {
                    out += ev.text;
                }
            } else if (ev.kind === EVENT_OPEN) {
                // 简单内容已不成立，仍须消费到闭标签，让调用方能继续读取兄弟元素。
                if (method === 'readSimpleText') out = undefined;
                this.depth += 1;
            } else {
                this.depth -= 1;
                if (this.depth < elementDepth) return out;
            }
        }
    }

    readNode(): XmlNode {
        this.assertActiveElement('readNode');
        const rootTag = this.activeTag;
        if (rootTag === undefined) {
            throw new Error('readNode() requires an active unconsumed open element');
        }
        this.activeTag = undefined;

        const targetDepth = this.depth - 1;
        const baseOffset = rootTag.startOffset;
        const subtreeHolder = { source: '' };
        const rootNsScope = detachNsScopeRoot(rootTag.nsScope);
        const rootNode = new XmlNode(
            subtreeHolder,
            undefined,
            detachString(rootTag.name),
            detachOptionalString(rootTag.namespace),
            detachOptionalString(rootTag.prefix),
            detachAttrs(rootTag.attrs()),
            0,
            rootNsScope,
        );
        const nodeStack: XmlNode[] = [rootNode];
        const detachedNsStack: XmlNsScope[] = [rootNsScope];

        while (true) {
            const ev = this.nextEvent();
            if (ev === undefined) {
                throw new XmlError('MALFORMED_XML', 'Unexpected end of XML document');
            }
            if (ev.kind === EVENT_TEXT) {
                nodeStack[nodeStack.length - 1]?._appendText(detachString(ev.text));
            } else if (ev.kind === EVENT_OPEN) {
                this.depth += 1;
                const parent = nodeStack[nodeStack.length - 1];
                const parentNsScope = detachedNsStack[detachedNsStack.length - 1] ?? ROOT_NS_SCOPE;
                const childNsScope = extendDetachedNsScope(parentNsScope, ev.ownNs);
                const child = new XmlNode(
                    subtreeHolder,
                    parent,
                    detachString(ev.name),
                    detachOptionalString(ev.namespace),
                    detachOptionalString(ev.prefix),
                    detachAttrs(ev.attrs()),
                    ev.startOffset - baseOffset,
                    childNsScope,
                );
                parent?._appendChildElement(child);
                nodeStack.push(child);
                detachedNsStack.push(childNsScope);
            } else {
                this.depth -= 1;
                const closed = nodeStack.pop();
                detachedNsStack.pop();
                closed?._setEndOffset(ev.endOffset - baseOffset);
                if (this.depth === targetDepth) {
                    subtreeHolder.source = detachString(
                        this.source.slice(baseOffset, ev.endOffset),
                    );
                    return rootNode;
                }
            }
        }
    }

    skipElement(): void {
        this.assertActiveElement('skipElement');
        this.activeTag = undefined;
        this.skipToDepth(this.depth - 1);
    }

    drainAndVerify(): void {
        while (this.nextEvent() !== undefined) {
            // 排空剩余分块并触发 saxes.close()，保证尾部语法错误被严格检查
        }
        if (!this.sawRoot) {
            throw new XmlError('EMPTY_DOCUMENT', 'XML document has no root element');
        }
    }

    markFinished(): void {
        this.finished = true;
    }

    private assertActiveElement(methodName: string): void {
        if (this.finished) {
            throw new Error('XmlReader cannot be used after readXml() has completed');
        }
        if (this.depth <= this.minDepth) {
            throw new Error(`${methodName}() requires an active unconsumed open element`);
        }
    }

    private skipToDepth(targetDepth: number): void {
        while (this.depth > targetDepth) {
            const ev = this.nextEvent();
            if (ev === undefined) {
                throw new XmlError('MALFORMED_XML', 'Unexpected end of XML document');
            }
            if (ev.kind === EVENT_OPEN) {
                this.depth += 1;
            } else if (ev.kind === EVENT_CLOSE) {
                this.depth -= 1;
            }
        }
    }

    private nextEvent(): StreamEvent | undefined {
        while (this.head >= this.events.length) {
            this.events.length = 0;
            this.head = 0;

            if (this.parseError !== undefined) {
                throw this.parseError;
            }
            if (this.closed) {
                return undefined;
            }

            if (this.cursor < this.source.length) {
                let end = Math.min(this.cursor + this.chunkSize, this.source.length);
                // 避免在 UTF-16 代理对中间切断
                if (end < this.source.length) {
                    const lastCode = this.source.charCodeAt(end - 1);
                    if (lastCode >= 0xd800 && lastCode <= 0xdbff) {
                        end += 1;
                    }
                }
                const chunk = this.source.slice(this.cursor, end);
                this.cursor = end;
                this.parser.write(chunk);
            } else {
                this.closed = true;
                this.parser.close();
            }
        }
        return this.events[this.head++];
    }
}

/**
 * 内部辅助：允许单元测试指定小分块大小以覆盖跨块边界解析行为。
 * @internal
 */
export function readXmlWithChunkSize<T>(
    rawSource: string,
    fn: (reader: XmlReader) => T,
    chunkSize: number,
): T {
    const source = normalizeXmlSource(rawSource);
    const reader = new ChunkedXmlReader(source, chunkSize);
    let result: T;
    try {
        result = fn(reader);
        reader.drainAndVerify();
    } finally {
        reader.markFinished();
    }
    return result;
}

/**
 * 同步流式读取 XML 字符串（自动剥离前导 UTF-8 BOM）。
 * @public
 */
export function readXml<T>(rawSource: string, fn: (reader: XmlReader) => T): T {
    return readXmlWithChunkSize(rawSource, fn, DEFAULT_CHUNK_SIZE);
}

/**
 * 按严格 UTF-8 解码字节流并同步流式读取。
 * @public
 */
export function readXmlBytes<T>(bytes: Uint8Array, fn: (reader: XmlReader) => T): T {
    return readXml(decodeXmlBytes(bytes), fn);
}
