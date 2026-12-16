import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

/** Transitional `vt:` Variant Types 命名空间。 */
export const DOC_PROPS_VT_NS =
    'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
/** Strict `vt:` Variant Types 命名空间。 */
export const DOC_PROPS_VT_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes';

/**
 * `vt:vector` 允许的基元类型（`ST_VectorBaseType`，ECMA-376 Part 1 §22.4.3.2）。
 * @public
 */
export type DocPropVectorBaseType =
    | 'variant'
    | 'i1'
    | 'i2'
    | 'i4'
    | 'i8'
    | 'ui1'
    | 'ui2'
    | 'ui4'
    | 'ui8'
    | 'r4'
    | 'r8'
    | 'lpstr'
    | 'lpwstr'
    | 'bstr'
    | 'date'
    | 'filetime'
    | 'bool'
    | 'cy'
    | 'error'
    | 'clsid';

/**
 * `vt:array` 允许的基元类型（`ST_ArrayBaseType`，ECMA-376 Part 1 §22.4.3.1）。
 * @public
 */
export type DocPropArrayBaseType =
    | 'variant'
    | 'i1'
    | 'i2'
    | 'i4'
    | 'int'
    | 'ui1'
    | 'ui2'
    | 'ui4'
    | 'uint'
    | 'r4'
    | 'r8'
    | 'decimal'
    | 'bstr'
    | 'date'
    | 'bool'
    | 'cy'
    | 'error';

/**
 * `vt:vector` 忠实只读模型（`CT_Vector`，ECMA-376 Part 1 §22.4.2.32）。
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
 * `vt:vstream` 忠实只读模型（`CT_Vstream`，ECMA-376 Part 1 §22.4.2.33）。
 * @public
 */
export interface DocPropVstream {
    readonly type: 'vstream';
    readonly version: string | undefined;
    readonly value: string;
}

/**
 * 文档属性 Variant Types 忠实只读联合类型（ECMA-376 Part 1 §22.4）。
 * 64 位整数（`i8` / `ui8`）与 `decimal` 保留规范化十进制字符串以避免 IEEE 754 精度损失。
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
    | { readonly type: 'r4' | 'r8'; readonly value: number }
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

const VECTOR_BASE_TYPES = new Set<string>([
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
]);

const ARRAY_BASE_TYPES = new Set<string>([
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
]);

const MAX_VARIANT_DEPTH = 32;

const XML_SIGNED_INT_PATTERN = /^[+-]?\d+$/;
const XML_UNSIGNED_INT_PATTERN = /^\+?\d+$/;
const XML_DECIMAL_PATTERN = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/;
const XML_FLOAT_PATTERN = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
const CY_PATTERN = /^[0-9]*\.[0-9]{4}$/;
const ERROR_PATTERN = /^0x[0-9A-Za-z]{8}$/;
const GUID_PATTERN = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;
const BASE64_PATTERN =
    /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/][AQgw]==|[A-Za-z0-9+/]{2}[AEIMQUYcgkosw048]=)?$/;
const XSD_DATETIME_PATTERN =
    /^(-?\d{4,})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?(Z|[+-]\d{2}:\d{2})?$/;

const MIN_I8 = -9223372036854775808n;
const MAX_I8 = 9223372036854775807n;
const MAX_UI8 = 18446744073709551615n;

/** 仅裁剪 XML 1.0 空白字符（`#x20 | #x9 | #xD | #xA`）。 */
export function trimXmlWhitespace(raw: string): string {
    return raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

/** 校验并规范化 `ST_Guid`（ECMA-376 `shared-commonSimpleTypes.xsd`）。 */
export function parseXmlGuid(
    raw: string,
    context: string,
    errorCode: XlsxErrorCode,
    partPath: string,
): string {
    const trimmed = trimXmlWhitespace(raw);
    if (!GUID_PATTERN.test(trimmed)) {
        throw new XlsxError(
            errorCode,
            `Invalid GUID ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return trimmed;
}

/** 校验并折叠 XML 空白后的 `xsd:base64Binary`。 */
export function parseXmlBase64(
    raw: string,
    context: string,
    errorCode: XlsxErrorCode,
    partPath: string,
): string {
    const compact = raw.replace(/[ \t\r\n]+/g, '');
    if (!BASE64_PATTERN.test(compact)) {
        throw new XlsxError(
            errorCode,
            `Invalid base64Binary ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return compact;
}

/** 严格解析 `xsd:int`（仅允许 XML 1.0 空白）。 */
export function parseStrictSignedInt(
    raw: string,
    min: number,
    max: number,
    context: string,
    errorCode: XlsxErrorCode,
    partPath: string,
): number {
    const trimmed = trimXmlWhitespace(raw);
    if (!XML_SIGNED_INT_PATTERN.test(trimmed)) {
        throw new XlsxError(
            errorCode,
            `Invalid integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < min || n > max) {
        throw new XlsxError(
            errorCode,
            `Integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

/** 严格解析无符号整数（仅允许 XML 1.0 空白）。 */
export function parseStrictUnsignedInt(
    raw: string,
    max: number,
    context: string,
    errorCode: XlsxErrorCode,
    partPath: string,
): number {
    const trimmed = trimXmlWhitespace(raw);
    if (!XML_UNSIGNED_INT_PATTERN.test(trimmed)) {
        throw new XlsxError(
            errorCode,
            `Invalid unsigned integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < 0 || n > max) {
        throw new XlsxError(
            errorCode,
            `Unsigned integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

/** 严格解析 `xsd:boolean`（仅允许 XML 1.0 空白）。 */
export function parseStrictBoolean(
    raw: string,
    context: string,
    errorCode: XlsxErrorCode,
    partPath: string,
): boolean {
    const trimmed = trimXmlWhitespace(raw);
    if (trimmed === '1' || trimmed === 'true') {
        return true;
    }
    if (trimmed === '0' || trimmed === 'false') {
        return false;
    }
    throw new XlsxError(
        errorCode,
        `Invalid boolean ${JSON.stringify(raw)} on ${context} in ${partPath}`,
        { path: partPath },
    );
}

/** 流式读取任意 `vt:*` 值元素。 */
export function readVariantElement(
    r: XmlReader,
    tag: XmlStartTag,
    expectedVtNs: string,
    errorCode: XlsxErrorCode,
    partPath: string,
    allowVariantWrapper: boolean,
    depth = 0,
): DocPropVariant {
    if (depth > MAX_VARIANT_DEPTH) {
        throw new XlsxError(
            errorCode,
            `Variant nesting depth exceeded limit (${MAX_VARIANT_DEPTH}) in ${partPath}`,
            { path: partPath },
        );
    }
    if (tag.namespace !== expectedVtNs) {
        throw new XlsxError(
            errorCode,
            `Unexpected element <${tag.name}> with namespace ${JSON.stringify(tag.namespace)} (expected ${JSON.stringify(expectedVtNs)}) in ${partPath}`,
            { path: partPath },
        );
    }

    switch (tag.name) {
        case 'empty':
        case 'null': {
            assertEmptyElement(r, `vt:${tag.name}`, errorCode, partPath);
            return { type: tag.name };
        }
        case 'i1':
            return {
                type: 'i1',
                value: parseStrictSignedInt(
                    r.readText(),
                    -128,
                    127,
                    '<vt:i1>',
                    errorCode,
                    partPath,
                ),
            };
        case 'i2':
            return {
                type: 'i2',
                value: parseStrictSignedInt(
                    r.readText(),
                    -32768,
                    32767,
                    '<vt:i2>',
                    errorCode,
                    partPath,
                ),
            };
        case 'i4':
        case 'int':
            return {
                type: tag.name,
                value: parseStrictSignedInt(
                    r.readText(),
                    -2147483648,
                    2147483647,
                    `<vt:${tag.name}>`,
                    errorCode,
                    partPath,
                ),
            };
        case 'i8': {
            const raw = r.readText();
            const trimmed = trimXmlWhitespace(raw);
            if (!XML_SIGNED_INT_PATTERN.test(trimmed)) {
                throw new XlsxError(
                    errorCode,
                    `Invalid i8 ${JSON.stringify(raw)} on <vt:i8> in ${partPath}`,
                    { path: partPath },
                );
            }
            const big = BigInt(trimmed);
            if (big < MIN_I8 || big > MAX_I8) {
                throw new XlsxError(
                    errorCode,
                    `i8 out of range ${JSON.stringify(raw)} on <vt:i8> in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: 'i8', value: big.toString() };
        }
        case 'ui1':
            return {
                type: 'ui1',
                value: parseStrictUnsignedInt(r.readText(), 255, '<vt:ui1>', errorCode, partPath),
            };
        case 'ui2':
            return {
                type: 'ui2',
                value: parseStrictUnsignedInt(r.readText(), 65535, '<vt:ui2>', errorCode, partPath),
            };
        case 'ui4':
        case 'uint':
            return {
                type: tag.name,
                value: parseStrictUnsignedInt(
                    r.readText(),
                    4294967295,
                    `<vt:${tag.name}>`,
                    errorCode,
                    partPath,
                ),
            };
        case 'ui8': {
            const raw = r.readText();
            const trimmed = trimXmlWhitespace(raw);
            if (!XML_UNSIGNED_INT_PATTERN.test(trimmed)) {
                throw new XlsxError(
                    errorCode,
                    `Invalid ui8 ${JSON.stringify(raw)} on <vt:ui8> in ${partPath}`,
                    { path: partPath },
                );
            }
            const big = BigInt(trimmed);
            if (big < 0n || big > MAX_UI8) {
                throw new XlsxError(
                    errorCode,
                    `ui8 out of range ${JSON.stringify(raw)} on <vt:ui8> in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: 'ui8', value: big.toString() };
        }
        case 'r4':
        case 'r8': {
            const raw = r.readText();
            const trimmed = trimXmlWhitespace(raw);
            if (!XML_FLOAT_PATTERN.test(trimmed)) {
                throw new XlsxError(
                    errorCode,
                    `Invalid floating point ${JSON.stringify(raw)} on <vt:${tag.name}> in ${partPath}`,
                    { path: partPath },
                );
            }
            const parsed = Number(trimmed);
            const n = tag.name === 'r4' ? Math.fround(parsed) : parsed;
            if (!Number.isFinite(n)) {
                throw new XlsxError(
                    errorCode,
                    `Non-finite floating point ${JSON.stringify(raw)} on <vt:${tag.name}> in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: tag.name, value: n === 0 ? 0 : n };
        }
        case 'decimal': {
            const raw = r.readText();
            const trimmed = trimXmlWhitespace(raw);
            if (!XML_DECIMAL_PATTERN.test(trimmed)) {
                throw new XlsxError(
                    errorCode,
                    `Invalid decimal ${JSON.stringify(raw)} on <vt:decimal> in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: 'decimal', value: trimmed };
        }
        case 'lpstr':
        case 'lpwstr':
        case 'bstr':
            return { type: tag.name, value: r.readText() };
        case 'date':
        case 'filetime': {
            const raw = r.readText();
            const trimmed = trimXmlWhitespace(raw);
            if (!isValidXsdDateTime(trimmed)) {
                throw new XlsxError(
                    errorCode,
                    `Invalid xsd:dateTime ${JSON.stringify(raw)} on <vt:${tag.name}> in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: tag.name, value: trimmed };
        }
        case 'bool':
            return {
                type: 'bool',
                value: parseStrictBoolean(r.readText(), '<vt:bool>', errorCode, partPath),
            };
        case 'cy': {
            const raw = r.readText();
            const trimmed = trimXmlWhitespace(raw);
            if (!CY_PATTERN.test(trimmed)) {
                throw new XlsxError(
                    errorCode,
                    `Invalid currency ${JSON.stringify(raw)} on <vt:cy> in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: 'cy', value: trimmed };
        }
        case 'error': {
            const raw = r.readText();
            const trimmed = trimXmlWhitespace(raw);
            if (!ERROR_PATTERN.test(trimmed)) {
                throw new XlsxError(
                    errorCode,
                    `Invalid error code ${JSON.stringify(raw)} on <vt:error> in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: 'error', value: trimmed };
        }
        case 'clsid':
            return {
                type: 'clsid',
                value: parseXmlGuid(r.readText(), '<vt:clsid>', errorCode, partPath),
            };
        case 'blob':
        case 'oblob':
        case 'stream':
        case 'ostream':
        case 'storage':
        case 'ostorage':
            return {
                type: tag.name,
                value: parseXmlBase64(r.readText(), `<vt:${tag.name}>`, errorCode, partPath),
            };
        case 'vstream': {
            const rawVersion = tag.attr('version');
            const version =
                rawVersion !== undefined
                    ? parseXmlGuid(rawVersion, '<vt:vstream version>', errorCode, partPath)
                    : undefined;
            return {
                type: 'vstream',
                version,
                value: parseXmlBase64(r.readText(), '<vt:vstream>', errorCode, partPath),
            };
        }
        case 'variant': {
            if (!allowVariantWrapper) {
                throw new XlsxError(
                    errorCode,
                    `<vt:variant> is not allowed directly in this context in ${partPath}`,
                    { path: partPath },
                );
            }
            let inner: DocPropVariant | undefined;
            r.readChildren((child) => {
                if (inner !== undefined) {
                    throw new XlsxError(
                        errorCode,
                        `<vt:variant> must contain exactly one child element in ${partPath}`,
                        { path: partPath },
                    );
                }
                inner = readVariantElement(
                    r,
                    child,
                    expectedVtNs,
                    errorCode,
                    partPath,
                    true,
                    depth + 1,
                );
            });
            if (inner === undefined) {
                throw new XlsxError(
                    errorCode,
                    `<vt:variant> requires a child value element in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: 'variant', value: inner };
        }
        case 'vector':
            return readVectorElement(r, tag, expectedVtNs, errorCode, partPath, depth + 1);
        case 'array':
            return readArrayElement(r, tag, expectedVtNs, errorCode, partPath, depth + 1);
        default:
            throw new XlsxError(
                errorCode,
                `Unknown variant element <vt:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
    }
}

/** 流式读取 `<vt:vector>` 元素。 */
export function readVectorElement(
    r: XmlReader,
    tag: XmlStartTag,
    expectedVtNs: string,
    errorCode: XlsxErrorCode,
    partPath: string,
    depth = 0,
): DocPropVector {
    if (tag.namespace !== expectedVtNs || tag.name !== 'vector') {
        throw new XlsxError(
            errorCode,
            `Expected <vt:vector> in namespace ${JSON.stringify(expectedVtNs)} in ${partPath}`,
            { path: partPath },
        );
    }

    const rawBaseType = tag.attr('baseType');
    if (rawBaseType === undefined) {
        throw new XlsxError(errorCode, `Missing required baseType on <vt:vector> in ${partPath}`, {
            path: partPath,
        });
    }
    const baseType = trimXmlWhitespace(rawBaseType);
    if (!VECTOR_BASE_TYPES.has(baseType)) {
        throw new XlsxError(
            errorCode,
            `Invalid baseType ${JSON.stringify(rawBaseType)} on <vt:vector> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawSize = tag.attr('size');
    if (rawSize === undefined) {
        throw new XlsxError(errorCode, `Missing required size on <vt:vector> in ${partPath}`, {
            path: partPath,
        });
    }
    const size = parseStrictUnsignedInt(
        rawSize,
        4294967295,
        '<vt:vector size>',
        errorCode,
        partPath,
    );

    const items: DocPropVariant[] = [];
    r.readChildren((child) => {
        if (child.namespace !== expectedVtNs || !VECTOR_BASE_TYPES.has(child.name)) {
            throw new XlsxError(
                errorCode,
                `Unexpected child <${child.name}> inside <vt:vector> in ${partPath}`,
                { path: partPath },
            );
        }
        if (baseType !== 'variant' && child.name !== baseType) {
            throw new XlsxError(
                errorCode,
                `Child <vt:${child.name}> does not match <vt:vector baseType="${baseType}"> in ${partPath}`,
                { path: partPath },
            );
        }
        if (baseType === 'variant' && child.name !== 'variant') {
            throw new XlsxError(
                errorCode,
                `Expected <vt:variant> child inside <vt:vector baseType="variant"> in ${partPath}`,
                { path: partPath },
            );
        }
        items.push(readVariantElement(r, child, expectedVtNs, errorCode, partPath, true, depth));
    });

    if (items.length === 0) {
        throw new XlsxError(errorCode, `<vt:vector> requires at least one item in ${partPath}`, {
            path: partPath,
        });
    }
    if (items.length !== size) {
        throw new XlsxError(
            errorCode,
            `<vt:vector> size (${size}) does not match item count (${items.length}) in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        type: 'vector',
        baseType: baseType as DocPropVectorBaseType,
        size,
        items,
    };
}

function readArrayElement(
    r: XmlReader,
    tag: XmlStartTag,
    expectedVtNs: string,
    errorCode: XlsxErrorCode,
    partPath: string,
    depth: number,
): DocPropArray {
    const rawBaseType = tag.attr('baseType');
    if (rawBaseType === undefined) {
        throw new XlsxError(errorCode, `Missing required baseType on <vt:array> in ${partPath}`, {
            path: partPath,
        });
    }
    const baseType = trimXmlWhitespace(rawBaseType);
    if (!ARRAY_BASE_TYPES.has(baseType)) {
        throw new XlsxError(
            errorCode,
            `Invalid baseType ${JSON.stringify(rawBaseType)} on <vt:array> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawLBounds = tag.attr('lBounds');
    const rawUBounds = tag.attr('uBounds');
    if (rawLBounds === undefined || rawUBounds === undefined) {
        throw new XlsxError(
            errorCode,
            `Missing required lBounds/uBounds on <vt:array> in ${partPath}`,
            { path: partPath },
        );
    }
    const lBounds = parseStrictSignedInt(
        rawLBounds,
        -2147483648,
        2147483647,
        '<vt:array lBounds>',
        errorCode,
        partPath,
    );
    const uBounds = parseStrictSignedInt(
        rawUBounds,
        -2147483648,
        2147483647,
        '<vt:array uBounds>',
        errorCode,
        partPath,
    );
    if (uBounds < lBounds) {
        throw new XlsxError(
            errorCode,
            `Invalid <vt:array> bounds: lBounds (${lBounds}) > uBounds (${uBounds}) in ${partPath}`,
            { path: partPath },
        );
    }

    const items: DocPropVariant[] = [];
    r.readChildren((child) => {
        if (child.namespace !== expectedVtNs || !ARRAY_BASE_TYPES.has(child.name)) {
            throw new XlsxError(
                errorCode,
                `Unexpected child <${child.name}> inside <vt:array> in ${partPath}`,
                { path: partPath },
            );
        }
        if (baseType !== 'variant' && child.name !== baseType) {
            throw new XlsxError(
                errorCode,
                `Child <vt:${child.name}> does not match <vt:array baseType="${baseType}"> in ${partPath}`,
                { path: partPath },
            );
        }
        if (baseType === 'variant' && child.name !== 'variant') {
            throw new XlsxError(
                errorCode,
                `Expected <vt:variant> child inside <vt:array baseType="variant"> in ${partPath}`,
                { path: partPath },
            );
        }
        items.push(readVariantElement(r, child, expectedVtNs, errorCode, partPath, true, depth));
    });

    const expectedLen = uBounds - lBounds + 1;
    if (items.length !== expectedLen) {
        throw new XlsxError(
            errorCode,
            `<vt:array> item count (${items.length}) does not match bounds length (${expectedLen}) in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        type: 'array',
        baseType: baseType as DocPropArrayBaseType,
        lBounds,
        uBounds,
        items,
    };
}

function assertEmptyElement(
    r: XmlReader,
    elemName: string,
    errorCode: XlsxErrorCode,
    partPath: string,
): void {
    const content = r.collectText();
    if (content.length > 0) {
        throw new XlsxError(
            errorCode,
            `Unexpected text content ${JSON.stringify(content)} inside empty element <${elemName}> in ${partPath}`,
            { path: partPath },
        );
    }
}

function isValidXsdDateTime(value: string): boolean {
    const m = XSD_DATETIME_PATTERN.exec(value);
    if (m === null) {
        return false;
    }
    const year = Number(m[1]);
    const month = Number(m[2]);
    const day = Number(m[3]);
    const hour = Number(m[4]);
    const min = Number(m[5]);
    const sec = Number(m[6]);
    const frac = m[7];
    const tz = m[8];

    if (year === 0 || month < 1 || month > 12 || !isValidCalendarDay(year, month, day)) {
        return false;
    }
    if (hour === 24) {
        if (min !== 0 || sec !== 0 || (frac !== undefined && /[^0]/.test(frac))) {
            return false;
        }
    } else if (hour > 23 || min > 59 || sec > 59) {
        return false;
    }
    if (tz !== undefined && !isValidTimezone(tz)) {
        return false;
    }
    return true;
}

function isValidCalendarDay(year: number, month: number, day: number): boolean {
    if (day < 1) return false;
    const isLeap = (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
    const maxDays = [31, isLeap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    const limit = maxDays[month - 1];
    return limit !== undefined && day <= limit;
}

function isValidTimezone(tz: string): boolean {
    if (tz === 'Z') return true;
    const h = Number(tz.slice(1, 3));
    const m = Number(tz.slice(4, 6));
    if (m > 59) return false;
    if (h > 14 || (h === 14 && m !== 0)) return false;
    return true;
}
