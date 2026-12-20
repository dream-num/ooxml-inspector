import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

const FUNCTION_TYPES = ['m', 'v', 's', 'c', 'r', 'p', 'k'] as const;
const SET_ORDERS = ['u', 'a', 'd', 'aa', 'ad', 'na', 'nd'] as const;
const KPI_PROPERTIES = ['v', 'g', 's', 't', 'w', 'm'] as const;

/**
 * 元数据字符串表的零基索引与集合标志（§18.9.13）。
 * @public
 */
export interface MetadataStringIndex {
    readonly x: number;
    readonly s: boolean | undefined;
}

/**
 * 元组及服务器格式声明（§18.9.16）。颜色保留十六进制大小写。
 * @public
 */
export interface MdxTuple {
    readonly type: 't';
    readonly c: number | undefined;
    readonly ct: string | undefined;
    readonly si: number | undefined;
    readonly fi: number | undefined;
    readonly bc: string | undefined;
    readonly fc: string | undefined;
    readonly i: boolean | undefined;
    readonly u: boolean | undefined;
    readonly st: boolean | undefined;
    readonly b: boolean | undefined;
    readonly n: readonly MetadataStringIndex[];
}

/**
 * 集合定义的字符串索引、排序和成员声明（§18.9.12）。
 * @public
 */
export interface MdxSet {
    readonly type: 'ms';
    readonly ns: number;
    readonly c: number | undefined;
    readonly o: (typeof SET_ORDERS)[number] | undefined;
    readonly n: readonly MetadataStringIndex[];
}

/**
 * 成员名称和属性名称的字符串索引（§18.9.14）。
 * @public
 */
export interface MdxMemberProperty {
    readonly type: 'p';
    readonly n: number;
    readonly np: number;
}

/**
 * KPI 名称索引与属性代码（§18.9.5）。
 * @public
 */
export interface MdxKpi {
    readonly type: 'k';
    readonly n: number;
    readonly np: number;
    readonly p: (typeof KPI_PROPERTIES)[number];
}

/**
 * MDX 元数据记录（§18.9.6）。连接名称的字符串索引和函数代码独立于实际子元素。
 * @public
 */
export interface MdxRecord {
    readonly n: number;
    readonly f: (typeof FUNCTION_TYPES)[number];
    readonly value: MdxTuple | MdxSet | MdxMemberProperty | MdxKpi;
}

/**
 * MDX 元数据集合（§18.9.7），保留声明计数和记录顺序。
 * @public
 */
export interface MdxMetadata {
    readonly count: number | undefined;
    readonly mdx: readonly MdxRecord[];
}

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_METADATA', `${reason} in ${path}`, { path });
}

function optional<T>(
    tag: XmlStartTag,
    path: string,
    key: string,
    parse: (s: string) => T | undefined,
) {
    const raw = tag.attr(key);
    if (raw === undefined) return undefined;
    const trimmed = trimXmlWs(raw);
    const value = trimmed === trimmed.trim() ? parse(trimmed) : undefined;
    if (value === undefined) throw invalid(path, `Invalid ${key} on <${tag.name}>`);
    return value;
}

export function requiredIndex(tag: XmlStartTag, path: string, key: string) {
    const n = optional(tag, path, key, parseUnsignedInt);
    if (n === undefined) throw invalid(path, `Missing ${key} on <${tag.name}>`);
    return n;
}

function choice<const T extends string>(
    tag: XmlStartTag,
    path: string,
    key: string,
    values: readonly T[],
) {
    const raw = tag.attr(key);
    const value = values.find((v) => v === raw);
    if (value === undefined) throw invalid(path, `Missing or invalid ${key} on <${tag.name}>`);
    return value;
}

function color(value: string) {
    return /^[a-fA-F0-9]{8}$/.test(value) ? value : undefined;
}

export function readLeaf(r: XmlReader, tag: XmlStartTag, path: string) {
    r.readChildren((child) => {
        if (
            child.namespace === 'http://schemas.openxmlformats.org/markup-compatibility/2006' &&
            child.name === 'AlternateContent'
        )
            return;
        throw invalid(path, `Unexpected <${child.name}> in <${tag.name}>`);
    });
}

function readMembers(r: XmlReader, tag: XmlStartTag, path: string) {
    const n: MetadataStringIndex[] = [];
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'n') throw invalid(path, `Expected empty <n> in <${tag.name}>`);
        readLeaf(r, child, path);
        n.push({
            x: requiredIndex(child, path, 'x'),
            s: optional(child, path, 's', parseXmlBoolean),
        });
    });
    return n;
}

function readValue(r: XmlReader, tag: XmlStartTag, path: string): MdxRecord['value'] {
    const uint = (key: string) => optional(tag, path, key, parseUnsignedInt);
    const bool = (key: string) => optional(tag, path, key, parseXmlBoolean);
    switch (tag.name) {
        case 't': {
            const ct = tag.attr('ct');
            return {
                type: 't',
                c: uint('c'),
                ct: ct === undefined ? undefined : decodeXstring(ct),
                si: uint('si'),
                fi: uint('fi'),
                bc: optional(tag, path, 'bc', color),
                fc: optional(tag, path, 'fc', color),
                i: bool('i'),
                u: bool('u'),
                st: bool('st'),
                b: bool('b'),
                n: readMembers(r, tag, path),
            };
        }
        case 'ms':
            return {
                type: 'ms',
                ns: requiredIndex(tag, path, 'ns'),
                c: uint('c'),
                o: tag.attr('o') === undefined ? undefined : choice(tag, path, 'o', SET_ORDERS),
                n: readMembers(r, tag, path),
            };
        case 'p':
        case 'k': {
            const n = requiredIndex(tag, path, 'n');
            const np = requiredIndex(tag, path, 'np');
            readLeaf(r, tag, path);
            if (tag.name === 'p') return { type: 'p', n, np };
            return { type: 'k', n, np, p: choice(tag, path, 'p', KPI_PROPERTIES) };
        }
        default:
            throw invalid(path, `Unexpected <${tag.name}> in <mdx>`);
    }
}

export function readMdxMetadata(r: XmlReader, tag: XmlStartTag, path: string): MdxMetadata {
    const count = optional(tag, path, 'count', parseUnsignedInt);
    const mdx: MdxRecord[] = [];
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'mdx')
            throw invalid(path, `Unexpected <${child.name}> in <mdxMetadata>`);
        const n = requiredIndex(child, path, 'n');
        const f = choice(child, path, 'f', FUNCTION_TYPES);
        let value: MdxRecord['value'] | undefined;
        r.readChildren((item) => {
            if (item.namespace !== tag.namespace) return;
            if (value) throw invalid(path, 'Multiple values in <mdx>');
            value = readValue(r, item, path);
        });
        if (!value) throw invalid(path, 'Missing value in <mdx>');
        mdx.push({ n, f, value });
    });
    if (!mdx.length) throw invalid(path, 'Missing <mdx> in <mdxMetadata>');
    return { count, mdx };
}
