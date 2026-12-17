import { SaxesParser } from 'saxes';
import type { SaxesAttributeNS, SaxesTagNS } from 'saxes';

import { decodeXmlBytes, normalizeXmlSource } from './decode.js';
import { XmlError } from './errors.js';
import type { CharRange } from './errors.js';

const XML_NS_URI = 'http://www.w3.org/XML/1998/namespace';
const XMLNS_URI = 'http://www.w3.org/2000/xmlns/';
const EMPTY_ATTRS: readonly XmlAttr[] = [];

/**
 * 不可变原型链命名空间作用域（`null` 原型，避免与 `Object.prototype` 属性冲突）。
 * @internal
 */
export type XmlNsScope = Readonly<Record<string, string>>;

/** @internal */
export const ROOT_NS_SCOPE: XmlNsScope = Object.assign(
    Object.create(null) as Record<string, string>,
    {
        xml: XML_NS_URI,
        xmlns: XMLNS_URI,
    },
);

/**
 * 若当前元素声明了新的 `xmlns` / `xmlns:*` 绑定，则在 `parent` 上派生子作用域；否则零分配复用 `parent`。
 * @internal
 */
export function extendNsScope(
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
        next[prefix] = uri;
    }
    return next ?? parent;
}

/** @internal */
export function lookupNsScope(scope: XmlNsScope, prefix: string): string | undefined {
    const uri = scope[prefix];
    return uri !== undefined && uri !== '' ? uri : undefined;
}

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

type NodeContent = undefined | string | XmlNode | Array<XmlNode | string>;

/** @internal */
export interface XmlSourceHolder {
    readonly source: string;
}

/**
 * 只读 XML 元素节点，保留命名空间、属性、子节点与原始源码切片。
 * @public
 */
export class XmlNode {
    private readonly sourceHolder: XmlSourceHolder;
    private readonly _parent: XmlNode | undefined;
    private readonly _attrs: readonly XmlAttr[];
    private readonly _nsScope: XmlNsScope;
    private _content: NodeContent;
    private readonly _startOffset: number;
    private _endOffset: number;

    /** 不含前缀的元素本地名。 */
    readonly name: string;
    /** 元素绑定的命名空间 URI，无命名空间时为 `undefined`。 */
    readonly namespace: string | undefined;
    /** 源码中的原始前缀（无前缀时为 `undefined`）。 */
    readonly prefix: string | undefined;

    /** @internal */
    constructor(
        sourceHolder: XmlSourceHolder,
        parent: XmlNode | undefined,
        name: string,
        namespace: string | undefined,
        prefix: string | undefined,
        attrs: readonly XmlAttr[],
        startOffset: number,
        nsScope: XmlNsScope = ROOT_NS_SCOPE,
    ) {
        this.sourceHolder = sourceHolder;
        this._parent = parent;
        this.name = name;
        this.namespace = namespace;
        this.prefix = prefix;
        this._attrs = attrs;
        this._nsScope = nsScope;
        this._content = undefined;
        this._startOffset = startOffset;
        this._endOffset = startOffset;
    }

    /** @internal */
    _appendChildElement(child: XmlNode): void {
        const cur = this._content;
        if (cur === undefined) {
            this._content = child;
        } else if (Array.isArray(cur)) {
            cur.push(child);
        } else {
            this._content = [cur, child];
        }
    }

    /** @internal */
    _appendText(text: string): void {
        if (text.length === 0) {
            return;
        }
        const cur = this._content;
        if (cur === undefined) {
            this._content = text;
        } else if (typeof cur === 'string') {
            this._content = cur + text;
        } else if (Array.isArray(cur)) {
            const lastIdx = cur.length - 1;
            const last = cur[lastIdx];
            if (typeof last === 'string') {
                cur[lastIdx] = last + text;
            } else {
                cur.push(text);
            }
        } else {
            this._content = [cur, text];
        }
    }

    /** @internal */
    _setEndOffset(endOffset: number): void {
        this._endOffset = endOffset;
    }

    /** 父元素节点，根元素返回 `undefined`。 */
    get parent(): XmlNode | undefined {
        return this._parent;
    }

    /** 元素在 `XmlDocument.source` 中的字符区间 `[start, end)`。 */
    get range(): CharRange {
        return { start: this._startOffset, end: this._endOffset };
    }

    /** 返回该元素在原始 XML 中的精确切片（不经重新序列化）。 */
    rawStr(): string {
        return this.sourceHolder.source.slice(this._startOffset, this._endOffset);
    }

    /** 返回无循环引用的纯数据 JSON 视图（省略 `parent` 回指，确保 `JSON.stringify` 安全）。 */
    toJSON(): {
        readonly name: string;
        readonly namespace: string | undefined;
        readonly prefix: string | undefined;
        readonly range: CharRange;
        readonly attrs: readonly XmlAttr[];
        readonly text: string;
        readonly children: readonly XmlNode[];
        readonly raw: string;
    } {
        return {
            name: this.name,
            namespace: this.namespace,
            prefix: this.prefix,
            range: this.range,
            attrs: this._attrs,
            text: this.text(),
            children: this.children(),
            raw: this.rawStr(),
        };
    }

    /** 返回全部非 `xmlns` / `xmlns:*` 声明属性。 */
    attrs(): readonly XmlAttr[] {
        return this._attrs;
    }

    /**
     * 按前缀解析当前元素作用域内的命名空间 URI（含从祖先继承与内置 `xml`/`xmlns` 前缀）：
     * - 传入 `''` 查询当前默认命名空间（`xmlns="..."`，被 `xmlns=""` 取消绑定时返回 `undefined`）；
     * - 前缀未绑定时返回 `undefined`。
     */
    resolveNamespace(prefix: string): string | undefined {
        return lookupNsScope(this._nsScope, prefix);
    }

    /**
     * 按本地名读取属性值：
     * - 未传 `namespaceUri` 时匹配无命名空间属性；
     * - 传入 `namespaceUri` 时精确匹配该命名空间 URI 与本地名。
     */
    attr(localName: string, namespaceUri?: string): string | undefined {
        const attrs = this._attrs;
        const len = attrs.length;
        if (len === 0) {
            return undefined;
        }
        const expectedNs = namespaceUri === '' ? undefined : namespaceUri;
        for (let i = 0; i < len; i++) {
            const a = attrs[i];
            if (a !== undefined && a.name === localName && a.namespace === expectedNs) {
                return a.value;
            }
        }
        return undefined;
    }

    /** 拼接全部直系文本与 CDATA 子节点，保留原始空白字符。 */
    text(): string {
        const cur = this._content;
        if (cur === undefined) {
            return '';
        }
        if (typeof cur === 'string') {
            return cur;
        }
        if (!Array.isArray(cur)) {
            return '';
        }
        let out = '';
        for (let i = 0; i < cur.length; i++) {
            const entry = cur[i];
            if (typeof entry === 'string') {
                out += entry;
            }
        }
        return out;
    }

    /** 按文档顺序拼接全部后代文本与 CDATA 内容。 */
    collectText(): string {
        const cur = this._content;
        if (cur === undefined) {
            return '';
        }
        if (typeof cur === 'string') {
            return cur;
        }
        if (!Array.isArray(cur)) {
            return cur.collectText();
        }
        let out = '';
        for (let i = 0; i < cur.length; i++) {
            const entry = cur[i];
            if (typeof entry === 'string') {
                out += entry;
            } else if (entry !== undefined) {
                out += entry.collectText();
            }
        }
        return out;
    }

    /** 按文档顺序无分配遍历全部直系子元素。 */
    forEachChild(fn: (child: XmlNode) => void): void {
        const cur = this._content;
        if (cur === undefined || typeof cur === 'string') {
            return;
        }
        if (!Array.isArray(cur)) {
            fn(cur);
            return;
        }
        for (let i = 0; i < cur.length; i++) {
            const entry = cur[i];
            if (entry !== undefined && typeof entry !== 'string') {
                fn(entry);
            }
        }
    }

    /** 返回全部直系子元素（按文档顺序）。 */
    children(): XmlNode[] {
        const cur = this._content;
        if (cur === undefined || typeof cur === 'string') {
            return [];
        }
        if (!Array.isArray(cur)) {
            return [cur];
        }
        const out: XmlNode[] = [];
        for (let i = 0; i < cur.length; i++) {
            const entry = cur[i];
            if (entry !== undefined && typeof entry !== 'string') {
                out.push(entry);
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
        const cur = this._content;
        if (cur === undefined || typeof cur === 'string') {
            return undefined;
        }
        if (!Array.isArray(cur)) {
            return matchesNode(cur, localName, namespaceUri) ? cur : undefined;
        }
        for (let i = 0; i < cur.length; i++) {
            const entry = cur[i];
            if (
                entry !== undefined &&
                typeof entry !== 'string' &&
                matchesNode(entry, localName, namespaceUri)
            ) {
                return entry;
            }
        }
        return undefined;
    }

    /** 返回全部匹配的直系子元素。 */
    childrenNamed(localName: string, namespaceUri?: string): XmlNode[] {
        const cur = this._content;
        if (cur === undefined || typeof cur === 'string') {
            return [];
        }
        if (!Array.isArray(cur)) {
            return matchesNode(cur, localName, namespaceUri) ? [cur] : [];
        }
        const out: XmlNode[] = [];
        for (let i = 0; i < cur.length; i++) {
            const entry = cur[i];
            if (
                entry !== undefined &&
                typeof entry !== 'string' &&
                matchesNode(entry, localName, namespaceUri)
            ) {
                out.push(entry);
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
        const cur = this._content;
        if (cur === undefined || typeof cur === 'string') {
            return undefined;
        }
        if (!Array.isArray(cur)) {
            if (matchesNode(cur, localName, namespaceUri)) {
                return cur;
            }
            return cur.findFirst(localName, namespaceUri);
        }
        for (let i = 0; i < cur.length; i++) {
            const entry = cur[i];
            if (entry !== undefined && typeof entry !== 'string') {
                if (matchesNode(entry, localName, namespaceUri)) {
                    return entry;
                }
                const nested = entry.findFirst(localName, namespaceUri);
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
        const cur = this._content;
        if (cur === undefined || typeof cur === 'string') {
            return;
        }
        if (!Array.isArray(cur)) {
            if (matchesNode(cur, localName, namespaceUri)) {
                out.push(cur);
            }
            cur.collectDescendants(localName, namespaceUri, out);
            return;
        }
        for (let i = 0; i < cur.length; i++) {
            const entry = cur[i];
            if (entry !== undefined && typeof entry !== 'string') {
                if (matchesNode(entry, localName, namespaceUri)) {
                    out.push(entry);
                }
                entry.collectDescendants(localName, namespaceUri, out);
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
        const source = normalizeXmlSource(rawSource);

        const parser = new SaxesParser({
            xmlns: true,
            position: true,
            defaultXMLVersion: '1.0',
            forceXMLVersion: true,
        });
        let parseError: XmlError | undefined;

        const doc = Object.create(XmlDocument.prototype) as XmlDocument;
        (doc as { source: string }).source = source;

        const startOffsetStack: number[] = [];
        const nodeStack: XmlNode[] = [];
        const nsScopeStack: XmlNsScope[] = [ROOT_NS_SCOPE];
        let rootNode: XmlNode | undefined;

        parser.on('error', (err) => {
            if (parseError === undefined) {
                parseError = new XmlError('MALFORMED_XML', err.message, {
                    line: Math.max(1, parser.line),
                    col: Math.max(1, parser.column),
                });
            }
        });

        parser.on('xmldecl', (decl) => {
            if (parseError === undefined && decl.version !== '1.0') {
                parseError = new XmlError(
                    'MALFORMED_XML',
                    `Unsupported XML version ${JSON.stringify(decl.version)}; only XML 1.0 is supported`,
                    {
                        line: Math.max(1, parser.line),
                        col: Math.max(1, parser.column),
                    },
                );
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

            const rawAttrs = tag.attributes as Record<string, SaxesAttributeNS>;
            let attrs: XmlAttr[] | undefined;
            for (const key in rawAttrs) {
                const rawAttr = rawAttrs[key];
                if (rawAttr === undefined || rawAttr.uri === XMLNS_URI) {
                    continue;
                }
                const attr: XmlAttr = {
                    name: rawAttr.local,
                    namespace: rawAttr.uri !== '' ? rawAttr.uri : undefined,
                    prefix: rawAttr.prefix !== '' ? rawAttr.prefix : undefined,
                    value: rawAttr.value,
                };
                if (attrs === undefined) {
                    attrs = [attr];
                } else {
                    attrs.push(attr);
                }
            }

            const parent = nodeStack[nodeStack.length - 1];
            const parentNsScope = nsScopeStack[nsScopeStack.length - 1] ?? ROOT_NS_SCOPE;
            const nsScope = extendNsScope(parentNsScope, tag.ns);
            const node = new XmlNode(
                doc,
                parent,
                tag.local,
                tag.uri !== '' ? tag.uri : undefined,
                tag.prefix !== '' ? tag.prefix : undefined,
                attrs ?? EMPTY_ATTRS,
                startOffset,
                nsScope,
            );

            if (parent !== undefined) {
                parent._appendChildElement(node);
            } else {
                rootNode = node;
            }
            nodeStack.push(node);
            nsScopeStack.push(nsScope);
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
            nsScopeStack.pop();
            closed?._setEndOffset(parser.position);
        });

        parser.write(source).close();

        if (parseError !== undefined) {
            throw parseError;
        }
        if (rootNode === undefined) {
            throw new XmlError('EMPTY_DOCUMENT', 'XML document has no root element');
        }

        (doc as { root: XmlNode }).root = rootNode;
        return doc;
    }

    /** 按严格 UTF-8 解码字节流并解析为 `XmlDocument`。 */
    static parseBytes(bytes: Uint8Array): XmlDocument {
        return XmlDocument.parse(decodeXmlBytes(bytes));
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
