import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseDateTime, parseGuid, parseOnOff, trimXmlWs } from '../../common/xml-attr.js';
import { DocxError } from '../../errors.js';

/**
 * `vt:vector` 允许的基元类型（`ST_VectorBaseType`，ECMA-376 Part 1 §22.4.3.4）。
 * @public
 */
export type DocPropVectorBaseType = (typeof VECTOR_BASE_TYPES)[number];

/**
 * `vt:array` 允许的基元类型（`ST_ArrayBaseType`，ECMA-376 Part 1 §22.4.3.1）。
 * @public
 */
export type DocPropArrayBaseType = (typeof ARRAY_BASE_TYPES)[number];

/**
 * `vt:vector` 忠实只读模型（`CT_Vector`，ECMA-376 Part 1 §22.4.2.33）。
 * @public
 */
export interface DocPropVector {
    readonly type: 'vector';
    readonly baseType: DocPropVectorBaseType;
    readonly size: number;
    readonly items: readonly DocPropVariant[];
}

/**
 * `vt:array` 忠实只读模型（`CT_Array`，ECMA-376 Part 1 §22.4.2.1）。
 * @public
 */
export interface DocPropArray {
    readonly type: 'array';
    readonly baseType: DocPropArrayBaseType;
    readonly lBounds: number;
    readonly uBounds: number;
    readonly items: readonly DocPropVariant[];
}

/**
 * `vt:vstream` 忠实只读模型（`CT_Vstream`，ECMA-376 Part 1 §22.4.2.34）。
 * @public
 */
export interface DocPropVstream {
    readonly type: 'vstream';
    readonly version: string | undefined;
    readonly value: string;
}

/**
 * 文档属性 Variant Types 忠实只读联合类型（ECMA-376 Part 1 §22.4）。
 * 64 位整数（`i8` / `ui8`）与 `decimal` 保留十进制字符串以避免 IEEE 754 精度损失。
 * `r4` / `r8` 的有限值用数字表示，特殊值保留 `INF`、`-INF`、`NaN` 字面量。
 * @public
 */
export type DocPropVariant =
    | { readonly type: 'empty' }
    | { readonly type: 'null' }
    | {
          readonly type: 'i1' | 'i2' | 'i4' | 'int' | 'ui1' | 'ui2' | 'ui4' | 'uint';
          readonly value: number;
      }
    | { readonly type: 'i8' | 'ui8'; readonly value: string }
    | { readonly type: 'r4' | 'r8'; readonly value: number | 'INF' | '-INF' | 'NaN' }
    | { readonly type: 'decimal'; readonly value: string }
    | { readonly type: 'lpstr' | 'lpwstr' | 'bstr'; readonly value: string }
    | { readonly type: 'date' | 'filetime'; readonly value: string }
    | { readonly type: 'bool'; readonly value: boolean }
    | { readonly type: 'cy' | 'error' | 'clsid'; readonly value: string }
    | {
          readonly type: 'blob' | 'oblob' | 'stream' | 'ostream' | 'storage' | 'ostorage';
          readonly value: string;
      }
    | DocPropVstream
    | { readonly type: 'variant'; readonly value: DocPropVariant }
    | DocPropVector
    | DocPropArray;

const VECTOR_BASE_TYPES = [
    'variant',
    'i1',
    'i2',
    'i4',
    'i8',
    'ui1',
    'ui2',
    'ui4',
    'ui8',
    'r4',
    'r8',
    'lpstr',
    'lpwstr',
    'bstr',
    'date',
    'filetime',
    'bool',
    'cy',
    'error',
    'clsid',
] as const;

const ARRAY_BASE_TYPES = [
    'variant',
    'i1',
    'i2',
    'i4',
    'int',
    'ui1',
    'ui2',
    'ui4',
    'uint',
    'r4',
    'r8',
    'decimal',
    'bstr',
    'date',
    'bool',
    'cy',
    'error',
] as const;

export interface PropertyHost {
    readonly path: string;
    readonly code: 'INVALID_CUSTOM_PROPERTIES' | 'INVALID_APP_PROPERTIES';
    readonly vt: string;
}

export function fail(host: PropertyHost, message: string): never {
    throw new DocxError(host.code, `${message} in ${host.path}`, { path: host.path });
}

export function simpleText(r: XmlReader, host: PropertyHost, name: string): string {
    return r.readSimpleText() ?? fail(host, `Expected simple text in <${name}>`);
}

export function integer(
    host: PropertyHost,
    raw: string | undefined,
    name: string,
    min = -2147483648,
    max = 2147483647,
): number {
    const text = trimXmlWs(raw ?? '');
    const n = Number(text);
    if (!/^[+-]?\d+$/.test(text) || n < min || n > max)
        fail(host, `Missing or invalid integer for ${name}`);
    return n === 0 ? 0 : n;
}

export function booleanValue(host: PropertyHost, raw: string): boolean {
    return parseOnOff(raw, true) ?? fail(host, 'Invalid xsd:boolean');
}

/** CT_Property、文档属性包装元素和 CT_Variant 均要求恰好一个值。 */
export function readValue(r: XmlReader, host: PropertyHost, depth = 0): DocPropVariant {
    let value: DocPropVariant | undefined;
    r.readChildren((tag) => {
        if (value || (depth === 0 && tag.name === 'variant'))
            fail(host, 'Expected a single direct variant value');
        value = readVariant(r, host, tag, depth);
    });
    return value ?? fail(host, 'Missing variant value');
}

function baseType<T extends string>(host: PropertyHost, tag: XmlStartTag, types: readonly T[]): T {
    const raw = tag.attr('baseType');
    return types.find((t) => t === raw) ?? fail(host, `Invalid baseType on <vt:${tag.name}>`);
}

function readItems(r: XmlReader, host: PropertyHost, depth: number, allowed: readonly string[]) {
    const items: DocPropVariant[] = [];
    r.readChildren((tag) => {
        if (!allowed.includes(tag.name))
            fail(host, `Unexpected <${tag.name}> in variant container`);
        items.push(readVariant(r, host, tag, depth + 1));
    });
    if (!items.length) fail(host, 'Missing variant items');
    return items;
}

const integerBounds = {
    i1: [-128, 127],
    i2: [-32768, 32767],
    i4: [-2147483648, 2147483647],
    int: [-2147483648, 2147483647],
    ui1: [0, 255],
    ui2: [0, 65535],
    ui4: [0, 4294967295],
    uint: [0, 4294967295],
} as const;

function readVariant(
    r: XmlReader,
    host: PropertyHost,
    tag: XmlStartTag,
    depth: number,
): DocPropVariant {
    if (depth > 32) fail(host, 'Variant nesting exceeds 32 levels');
    if (tag.namespace !== host.vt) fail(host, `Unexpected namespace on <${tag.name}>`);
    const type = tag.name;
    switch (type) {
        case 'variant':
            return { type, value: readValue(r, host, depth + 1) };
        case 'vector':
            return {
                type,
                baseType: baseType(host, tag, VECTOR_BASE_TYPES),
                size: integer(host, tag.attr('size'), 'size', 0, 4294967295),
                items: readItems(r, host, depth, VECTOR_BASE_TYPES),
            };
        case 'array':
            return {
                type,
                baseType: baseType(host, tag, ARRAY_BASE_TYPES),
                lBounds: integer(host, tag.attr('lBounds'), 'lBounds'),
                uBounds: integer(host, tag.attr('uBounds'), 'uBounds'),
                items: readItems(r, host, depth, ARRAY_BASE_TYPES),
            };
    }
    const version = tag.attr('version');
    const raw = simpleText(r, host, type);
    const text = trimXmlWs(raw);
    switch (type) {
        case 'empty':
        case 'null':
            if (raw !== '') break;
            return { type };
        case 'lpstr':
        case 'lpwstr':
        case 'bstr':
            return { type, value: raw };
        case 'bool':
            return { type, value: booleanValue(host, text) };
        case 'i1':
        case 'i2':
        case 'i4':
        case 'int':
        case 'ui1':
        case 'ui2':
        case 'ui4':
        case 'uint': {
            const [min, max] = integerBounds[type];
            return { type, value: integer(host, text, type, min, max) };
        }
        case 'i8':
        case 'ui8': {
            if (!/^[+-]?\d+$/.test(text)) break;
            const digits = text.replace(/^[+-]?0*/, '');
            if (digits.length > 20) break;
            const n = BigInt((text.startsWith('-') ? '-' : '') + (digits || '0'));
            if (type === 'i8' ? BigInt.asIntN(64, n) !== n : BigInt.asUintN(64, n) !== n) break;
            return { type, value: n.toString() };
        }
        case 'decimal':
            if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(text)) break;
            return { type, value: text };
        case 'r4':
        case 'r8': {
            if (text === 'INF' || text === '-INF' || text === 'NaN') return { type, value: text };
            if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) break;
            const value = type === 'r4' ? Math.fround(Number(text)) : Number(text);
            if (!Number.isFinite(value)) break;
            return { type, value: value === 0 ? 0 : value };
        }
        case 'date':
        case 'filetime':
            if (!parseDateTime(text)) break;
            return { type, value: text };
        case 'clsid':
            if (!parseGuid(text)) break;
            return { type, value: text };
        case 'cy':
            if (!/^\d*\.\d{4}$/.test(text)) break;
            return { type, value: text };
        case 'error':
            if (!/^0x[0-9A-Za-z]{8}$/.test(text)) break;
            return { type, value: text };
        case 'blob':
        case 'oblob':
        case 'stream':
        case 'ostream':
        case 'storage':
        case 'ostorage':
        case 'vstream': {
            const value = raw.replace(/[ \t\r\n]/g, '');
            if (
                !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/][AQgw]==|[A-Za-z0-9+/]{2}[AEIMQUYcgkosw048]=)?$/.test(
                    value,
                )
            )
                break;
            if (type !== 'vstream') return { type, value };
            return {
                type,
                value,
                version:
                    version === undefined
                        ? undefined
                        : (parseGuid(version) ?? fail(host, 'Invalid vstream version')),
            };
        }
    }
    fail(host, `Invalid variant <vt:${type}>`);
}
