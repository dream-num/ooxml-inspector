import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseCellRange } from '../../common/cell-ref.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作簿函数分组（ECMA-376 Part 1 §18.2.14–15）。
 * @public
 */
export interface FunctionGroups {
    /** 内建分组数量，与显式列出的分组数无关。 */
    readonly builtInGroupCount: number | undefined;
    readonly items: readonly { readonly name: string | undefined }[];
}

/**
 * 单条文件恢复声明（ECMA-376 Part 1 §18.2.11），不补齐省略的开关。
 * @public
 */
export interface FileRecoveryPr {
    readonly autoRecover: boolean | undefined;
    readonly crashSave: boolean | undefined;
    readonly dataExtractLoad: boolean | undefined;
    readonly repairLoad: boolean | undefined;
}

function invalid(path: string, reason: string): never {
    throw new XlsxError('INVALID_WORKBOOK', `${reason} in ${path}`, { path });
}

export function readConformance(root: XmlStartTag, path: string) {
    const raw = root.attr('conformance');
    if (raw === undefined || raw === 'strict' || raw === 'transitional') return raw;
    return invalid(path, 'Invalid conformance on <workbook>');
}

function checkLeaf(r: XmlReader, tag: XmlStartTag, path: string) {
    r.readChildren((child) => {
        if (child.namespace === tag.namespace)
            invalid(path, `Unexpected <${child.name}> in <${tag.name}>`);
    });
}

function optional<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (text: string) => T | undefined,
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const value = trimXmlWs(raw) === raw.trim() ? parse(raw) : undefined;
    return value ?? invalid(path, `Invalid ${name} on <${tag.name}>`);
}

export function readFunctionGroups(r: XmlReader, tag: XmlStartTag, path: string): FunctionGroups {
    const builtInGroupCount = optional(tag, path, 'builtInGroupCount', parseUnsignedInt);
    const items: { name: string | undefined }[] = [];
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'functionGroup')
            invalid(path, `Unexpected <${child.name}> in <functionGroups>`);
        const name = child.attr('name');
        items.push({ name: name === undefined ? undefined : decodeXstring(name) });
        checkLeaf(r, child, path);
    });
    return { builtInGroupCount, items };
}

export function readOleSize(r: XmlReader, tag: XmlStartTag, path: string) {
    const ref = tag.attr('ref');
    if (ref === undefined || !parseCellRange(ref))
        throw new XlsxError('INVALID_CELL_REF', `Missing or invalid ref on <oleSize> in ${path}`, {
            path,
        });
    checkLeaf(r, tag, path);
    return { ref };
}

export function readFileRecoveryPr(r: XmlReader, tag: XmlStartTag, path: string): FileRecoveryPr {
    const value = {
        autoRecover: optional(tag, path, 'autoRecover', parseXmlBoolean),
        crashSave: optional(tag, path, 'crashSave', parseXmlBoolean),
        dataExtractLoad: optional(tag, path, 'dataExtractLoad', parseXmlBoolean),
        repairLoad: optional(tag, path, 'repairLoad', parseXmlBoolean),
    };
    checkLeaf(r, tag, path);
    return value;
}
