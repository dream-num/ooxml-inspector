import { PartParseContext } from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    MATH_NS,
    MATH_STRICT_NS,
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    W14_NS,
    W15_NS,
    W16CEX_NS,
    W16CID_NS,
    WORD_NS,
    WORD_STRICT_NS,
} from '../../common/namespace.js';
import { parseOnOff } from '../../common/xml-attr.js';
import { DocxError, type DocxErrorCode } from '../../errors.js';

export interface WordHost {
    readonly tableDepth?: number;
    readonly mceDepth?: number;
    readonly drawingDepth?: number;
    readonly groupDepth?: number;
    readonly sdtDepth?: number;
    readonly inlineDepth?: number;
    readonly revisionDepth?: number;
    readonly inDeletion?: boolean;
    readonly ns: string;
    readonly relNs: string;
    readonly isStrict: boolean;
    readonly errorCode: DocxErrorCode;
    readonly partPath: string;
    readonly ctx: PartParseContext;
}

/** 宿主词法与关系命名空间均由根元素决定。 */
export function readWordRoot(
    r: XmlReader,
    partPath: string,
    name: string,
    errorCode: DocxErrorCode,
    extensionNs?: string,
) {
    const root = r.readRoot();
    const ns = root.namespace;
    if (
        root.name !== name ||
        !ns ||
        (extensionNs ? ns !== extensionNs : ns !== WORD_NS && ns !== WORD_STRICT_NS)
    ) {
        throw new DocxError(
            errorCode,
            `Expected WordprocessingML <${name}>, got <${root.name}> (${ns ?? 'no namespace'}) in ${partPath}`,
            { path: partPath },
        );
    }
    const isStrict = ns === WORD_STRICT_NS;
    const host: WordHost = {
        ns,
        relNs: isStrict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS,
        isStrict,
        errorCode,
        partPath,
        ctx: new PartParseContext(partPath),
    };
    return { root, host };
}

export function invalid(host: WordHost, message: string): never {
    throw new DocxError(host.errorCode, `${message} in ${host.partPath}`, { path: host.partPath });
}

function qualified(ns: string, name: string): string {
    switch (ns) {
        case W14_NS:
            return `w14:${name}`;
        case W15_NS:
            return `w15:${name}`;
        case W16CID_NS:
            return `w16cid:${name}`;
        case W16CEX_NS:
            return `w16cex:${name}`;
        default:
            return `w:${name}`;
    }
}

type Parser<T> = (raw: string, isStrict: boolean) => T | undefined;

export function oneOf<const T extends string>(values: readonly T[]): Parser<T> {
    return (raw) => values.find((value) => value === raw);
}

export function optional<T>(
    host: WordHost,
    tag: XmlStartTag,
    name: string,
    parse: Parser<T>,
    ns = host.ns,
): T | undefined {
    const raw = tag.attr(name, ns);
    if (raw === undefined) return undefined;
    const value = parse(raw, host.isStrict);
    if (value === undefined)
        invalid(
            host,
            `Invalid ${qualified(ns, name)} ${JSON.stringify(raw)} on <${qualified(host.ns, tag.name)}>`,
        );
    return value;
}

export function required<T>(host: WordHost, tag: XmlStartTag, name: string, parse: Parser<T>): T {
    const value = optional(host, tag, name, parse);
    if (value === undefined)
        invalid(host, `Missing ${qualified(host.ns, name)} on <${qualified(host.ns, tag.name)}>`);
    return value;
}

export function readOnOff(host: WordHost, tag: XmlStartTag): boolean {
    return optional(host, tag, 'val', parseOnOff) ?? true;
}

/** 默认跳过未列出的子树。完整序列拒绝未知宿主子元素，可指定允许重复的项。 */
export function readSequence(
    r: XmlReader,
    host: WordHost,
    parent: string,
    order: readonly string[],
    visit: (tag: XmlStartTag) => void,
    options?: { complete: boolean; repeatable?: readonly string[] },
): void {
    let last = -1;
    r.readChildren((tag) => {
        if (tag.namespace !== host.ns) return;
        const index = order.indexOf(tag.name);
        if (index < 0) {
            if (options?.complete)
                invalid(
                    host,
                    `Unexpected <${qualified(host.ns, tag.name)}> in <${qualified(host.ns, parent)}>`,
                );
            return;
        }
        if (index < last || (index === last && !options?.repeatable?.includes(tag.name)))
            invalid(
                host,
                `Duplicate or out-of-order <${qualified(host.ns, tag.name)}> in <${qualified(host.ns, parent)}>`,
            );
        last = index;
        visit(tag);
    });
}

export function readEmpty(r: XmlReader, host: WordHost, name: string): void {
    const text = r.readSimpleText();
    if (text === undefined || /[^ \t\r\n]/.test(text))
        invalid(host, `Expected empty <${qualified(host.ns, name)}>`);
}

export function isAlternateContent(tag: XmlStartTag): boolean {
    return (
        tag.namespace === 'http://schemas.openxmlformats.org/markup-compatibility/2006' &&
        tag.name === 'AlternateContent'
    );
}

export function isMath(host: WordHost, tag: XmlStartTag): boolean {
    return (
        tag.namespace === (host.isStrict ? MATH_STRICT_NS : MATH_NS) &&
        (tag.name === 'oMath' || tag.name === 'oMathPara')
    );
}

export const RANGE_MARKUP_ELEMENTS = new Set([
    'bookmarkStart',
    'bookmarkEnd',
    'moveFromRangeStart',
    'moveFromRangeEnd',
    'moveToRangeStart',
    'moveToRangeEnd',
    'commentRangeStart',
    'commentRangeEnd',
    'customXmlInsRangeStart',
    'customXmlInsRangeEnd',
    'customXmlDelRangeStart',
    'customXmlDelRangeEnd',
    'customXmlMoveFromRangeStart',
    'customXmlMoveFromRangeEnd',
    'customXmlMoveToRangeStart',
    'customXmlMoveToRangeEnd',
]);

// EG_RunLevelElts 中可同时出现在块级和段落内的宿主元素。
export const RUN_LEVEL_ELEMENTS = new Set([
    'proofErr',
    'permStart',
    'permEnd',
    ...RANGE_MARKUP_ELEMENTS,
    'ins',
    'del',
    'moveFrom',
    'moveTo',
]);

/** 仅在流式填充期间可写。 */
export type Mutable<T> = { -readonly [K in keyof T]: T[K] };
