import { SaxesParser } from 'saxes';
import type { SaxesAttributeNS, SaxesTagNS } from 'saxes';

import { XmlError } from './errors.js';
import type { CharRange, TextPos } from './errors.js';

const XMLNS_URI = 'http://www.w3.org/2000/xmlns/';

/**
 * XML 元素上单个非 `xmlns` 属性的只读视图。
 * @public
 */
export interface XmlAttr {
    readonly name: string;
    readonly namespace: string | undefined;
    readonly prefix: string | undefined;
    readonly value: string;
}

type ChildEntry =
    | { readonly kind: 'element'; readonly node: XmlNode }
    | { readonly kind: 'text'; readonly text: string };

/**
 * 只读 XML 元素节点，保留命名空间、属性、子节点与原始源码切片。
 * @public
 */
export class XmlNode {
    private readonly doc: XmlDocument;
    private readonly _parent: XmlNode | undefined;
    private readonly _attrs: readonly XmlAttr[];
    private readonly _children: ChildEntry[];
    private _range: CharRange;

    /** 不含前缀的元素本地名。 */
    readonly name: string;
    /** 元素绑定的命名空间 URI，无命名空间时为 `undefined`。 */
    readonly namespace: string | undefined;
    /** 源码中的原始前缀（无前缀时为 `undefined`）。 */
    readonly prefix: string | undefined;
    /** 元素起始 `<` 在源码中的 1-based 行列位置。 */
    readonly pos: TextPos;

    /** @internal */
    constructor(
        doc: XmlDocument,
        parent: XmlNode | undefined,
        name: string,
        namespace: string | undefined,
        prefix: string | undefined,
        attrs: readonly XmlAttr[],
        startOffset: number,
        pos: TextPos,
    ) {
        this.doc = doc;
        this._parent = parent;
        this.name = name;
        this.namespace = namespace;
        this.prefix = prefix;
        this._attrs = attrs;
        this._children = [];
        this._range = { start: startOffset, end: startOffset };
        this.pos = pos;
    }

    /** @internal */
    _appendChildElement(child: XmlNode): void {
        this._children.push({ kind: 'element', node: child });
    }

    /** @internal */
    _appendText(text: string): void {
        this._children.push({ kind: 'text', text });
    }

    /** @internal */
    _setEndOffset(endOffset: number): void {
        this._range = { start: this._range.start, end: endOffset };
    }

    /** 父元素节点，根元素返回 `undefined`。 */
    get parent(): XmlNode | undefined {
        return this._parent;
    }

    /** 元素在 `XmlDocument.source` 中的字符区间 `[start, end)`。 */
    get range(): CharRange {
        return this._range;
    }

    /** 返回该元素在原始 XML 中的精确切片（不经重新序列化）。 */
    rawStr(): string {
        return this.doc.source.slice(this._range.start, this._range.end);
    }

    /** 返回全部非 `xmlns` / `xmlns:*` 声明属性。 */
    attrs(): readonly XmlAttr[] {
        return this._attrs;
    }

    /**
     * 按本地名读取属性值：
     * - 未传 `namespaceUri` 时匹配无命名空间属性；
     * - 传入 `namespaceUri` 时精确匹配该命名空间 URI 与本地名。
     */
    attr(localName: string, namespaceUri?: string): string | undefined {
        const expectedNs = namespaceUri === '' ? undefined : namespaceUri;
        for (const a of this._attrs) {
            if (a.name === localName && a.namespace === expectedNs) {
                return a.value;
            }
        }
        return undefined;
    }

    /** 拼接全部直系文本与 CDATA 子节点，保留原始空白字符。 */
    text(): string {
        let out = '';
        for (const entry of this._children) {
            if (entry.kind === 'text') {
                out += entry.text;
            }
        }
        return out;
    }

    /** 按文档顺序拼接全部后代文本与 CDATA 内容。 */
    collectText(): string {
        let out = '';
        for (const entry of this._children) {
            if (entry.kind === 'text') {
                out += entry.text;
            } else {
                out += entry.node.collectText();
            }
        }
        return out;
    }

    /** 返回全部直系子元素（按文档顺序）。 */
    children(): XmlNode[] {
        const out: XmlNode[] = [];
        for (const entry of this._children) {
            if (entry.kind === 'element') {
                out.push(entry.node);
            }
        }
        return out;
    }

    /**
     * 返回首个匹配的直系子元素：
     * - 未传 `namespaceUri` 时按本地名匹配任意命名空间；
     * - 传入 `namespaceUri`（传 `''` 表示显式无命名空间）时精确匹配命名空间与本地名。
     */
    child(localName: string, namespaceUri?: string): XmlNode | undefined {
        for (const entry of this._children) {
            if (entry.kind === 'element' && matchesNode(entry.node, localName, namespaceUri)) {
                return entry.node;
            }
        }
        return undefined;
    }

    /** 返回全部匹配的直系子元素。 */
    childrenNamed(localName: string, namespaceUri?: string): XmlNode[] {
        const out: XmlNode[] = [];
        for (const entry of this._children) {
            if (entry.kind === 'element' && matchesNode(entry.node, localName, namespaceUri)) {
                out.push(entry.node);
            }
        }
        return out;
    }

    /** 按文档顺序返回全部匹配的后代元素（不含自身）。 */
    descendants(localName?: string, namespaceUri?: string): XmlNode[] {
        const out: XmlNode[] = [];
        this.collectDescendants(localName, namespaceUri, out);
        return out;
    }

    /** 返回首个匹配的后代元素（不含自身）。 */
    findFirst(localName: string, namespaceUri?: string): XmlNode | undefined {
        for (const entry of this._children) {
            if (entry.kind === 'element') {
                if (matchesNode(entry.node, localName, namespaceUri)) {
                    return entry.node;
                }
                const nested = entry.node.findFirst(localName, namespaceUri);
                if (nested !== undefined) {
                    return nested;
                }
            }
        }
        return undefined;
    }

    private collectDescendants(
        localName: string | undefined,
        namespaceUri: string | undefined,
        out: XmlNode[],
    ): void {
        for (const entry of this._children) {
            if (entry.kind === 'element') {
                if (matchesNode(entry.node, localName, namespaceUri)) {
                    out.push(entry.node);
                }
                entry.node.collectDescendants(localName, namespaceUri, out);
            }
        }
    }
}

/**
 * 只读 W3C XML 1.0 + Namespaces 文档树。
 * @public
 */
export class XmlDocument {
    /** 剥离前导 UTF-8 BOM 后的原始 XML 字符串。 */
    readonly source: string;
    /** 文档根元素。 */
    readonly root: XmlNode;

    private constructor(source: string, root: XmlNode) {
        this.source = source;
        this.root = root;
    }

    /** 解析 UTF-8 XML 字符串（自动剥离前导 UTF-8 BOM）。 */
    static parse(rawSource: string): XmlDocument {
        const source = rawSource.startsWith('\uFEFF') ? rawSource.slice(1) : rawSource;
        if (source.trim().length === 0) {
            throw new XmlError('EMPTY_DOCUMENT', 'XML document is empty');
        }
        const lineStarts = computeLineStarts(source);

        const parser = new SaxesParser({ xmlns: true, position: true });
        let parseError: XmlError | undefined;

        const doc = Object.create(XmlDocument.prototype) as {
            source: string;
            root: XmlNode;
        };
        doc.source = source;

        const startOffsetStack: number[] = [];
        const nodeStack: XmlNode[] = [];
        let rootNode: XmlNode | undefined;

        parser.on('error', (err) => {
            if (parseError === undefined) {
                parseError = new XmlError('MALFORMED_XML', err.message, {
                    line: parser.line,
                    col: parser.column,
                });
            }
        });

        parser.on('opentagstart', () => {
            if (parseError !== undefined) return;
            const openIdx = source.lastIndexOf('<', parser.position - 1);
            startOffsetStack.push(openIdx >= 0 ? openIdx : 0);
        });

        parser.on('opentag', (tag: SaxesTagNS) => {
            if (parseError !== undefined) return;

            const startOffset = startOffsetStack.pop() ?? 0;
            const pos = offsetToPos(lineStarts, startOffset);

            const attrs: XmlAttr[] = [];
            for (const rawAttr of Object.values(tag.attributes) as SaxesAttributeNS[]) {
                // 跳过 xmlns / xmlns:* 命名空间声明，只保留元素属性。
                if (rawAttr.uri === XMLNS_URI) {
                    continue;
                }
                attrs.push({
                    name: rawAttr.local,
                    namespace: rawAttr.uri !== '' ? rawAttr.uri : undefined,
                    prefix: rawAttr.prefix !== '' ? rawAttr.prefix : undefined,
                    value: rawAttr.value,
                });
            }

            const parent = nodeStack[nodeStack.length - 1];
            const node = new XmlNode(
                doc as XmlDocument,
                parent,
                tag.local,
                tag.uri !== '' ? tag.uri : undefined,
                tag.prefix !== '' ? tag.prefix : undefined,
                attrs,
                startOffset,
                pos,
            );

            if (parent !== undefined) {
                parent._appendChildElement(node);
            } else {
                rootNode = node;
            }
            nodeStack.push(node);
        });

        parser.on('text', (text) => {
            if (parseError !== undefined) return;
            nodeStack[nodeStack.length - 1]?._appendText(text);
        });

        parser.on('cdata', (text) => {
            if (parseError !== undefined) return;
            nodeStack[nodeStack.length - 1]?._appendText(text);
        });

        parser.on('closetag', () => {
            if (parseError !== undefined) return;
            const closed = nodeStack.pop();
            closed?._setEndOffset(parser.position);
        });

        parser.write(source).close();

        if (parseError !== undefined) {
            throw parseError;
        }
        if (rootNode === undefined) {
            throw new XmlError('EMPTY_DOCUMENT', 'XML document has no root element');
        }

        doc.root = rootNode;
        return doc as XmlDocument;
    }

    /** 按严格 UTF-8 解码字节流并解析为 `XmlDocument`。 */
    static parseBytes(bytes: Uint8Array): XmlDocument {
        let text: string;
        try {
            text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
        } catch (err) {
            const detail = err instanceof Error ? err.message : String(err);
            throw new XmlError('INVALID_UTF8', `XML is not valid UTF-8: ${detail}`);
        }
        return XmlDocument.parse(text);
    }

    /** 快捷代理 `this.root.descendants(localName, namespaceUri)`。 */
    descendants(localName?: string, namespaceUri?: string): XmlNode[] {
        return this.root.descendants(localName, namespaceUri);
    }

    /** 快捷代理 `this.root.findFirst(localName, namespaceUri)`。 */
    findFirst(localName: string, namespaceUri?: string): XmlNode | undefined {
        return this.root.findFirst(localName, namespaceUri);
    }
}

function matchesNode(
    node: XmlNode,
    localName: string | undefined,
    namespaceUri: string | undefined,
): boolean {
    if (localName !== undefined && node.name !== localName) {
        return false;
    }
    if (namespaceUri === undefined) {
        return true;
    }
    if (namespaceUri === '') {
        return node.namespace === undefined;
    }
    return node.namespace === namespaceUri;
}

function computeLineStarts(source: string): number[] {
    const starts = [0];
    for (let i = 0; i < source.length; i++) {
        if (source.charCodeAt(i) === 10) {
            starts.push(i + 1);
        }
    }
    return starts;
}

function offsetToPos(lineStarts: readonly number[], offset: number): TextPos {
    let lo = 0;
    let hi = lineStarts.length - 1;
    while (lo < hi) {
        const mid = (lo + hi + 1) >> 1;
        const midStart = lineStarts[mid] ?? 0;
        if (midStart <= offset) {
            lo = mid;
        } else {
            hi = mid - 1;
        }
    }
    const lineStart = lineStarts[lo] ?? 0;
    return {
        line: lo + 1,
        col: offset - lineStart + 1,
    };
}
