import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRef } from '../../common/cell-ref.js';
import { isSpreadsheetNs } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { validateWorksheetSqref } from './sqref.js';

/**
 * 工作表模拟分析方案集合（§18.3.1.76）。
 * @public
 */
export interface Scenarios {
    /** 当前选中的方案索引，从 0 开始。 */
    readonly current: number | undefined;
    /** 上次显示的方案索引，从 0 开始。 */
    readonly show: number | undefined;
    /** 方案摘要使用的结果区域引用原文。含整行、整列简写或绝对标记时记录一次 INVALID_VALUE。 */
    readonly sqref: string | undefined;
    readonly items: readonly Scenario[];
}

/**
 * 单个模拟分析方案（§18.3.1.75）。保护标志仅反映文件声明。
 * @public
 */
export interface Scenario {
    readonly name: string;
    readonly locked: boolean | undefined;
    readonly hidden: boolean | undefined;
    /** 文件声明的可变单元格数。实际条数取 inputCells.length。 */
    readonly count: number | undefined;
    readonly user: string | undefined;
    readonly comment: string | undefined;
    readonly inputCells: readonly ScenarioInputCell[];
}

/**
 * 一个 `<inputCells>` 元素描述一个可变单元格（§18.3.1.52）。
 * @public
 */
export interface ScenarioInputCell {
    readonly r: string;
    /** 解码后的输入文本，保留前导零和空字符串。 */
    readonly val: string;
    readonly deleted: boolean | undefined;
    readonly undone: boolean | undefined;
    readonly numFmtId: number | undefined;
}

function invalid(path: string, reason: string): never {
    throw new XlsxError('INVALID_WORKSHEET', `${reason} in ${path}`, { path });
}

function required(tag: XmlStartTag, key: string, path: string): string {
    return tag.attr(key) ?? invalid(path, `Missing ${key} on <${tag.name}>`);
}

function optional<T>(
    tag: XmlStartTag,
    key: string,
    path: string,
    parse: (value: string) => T | undefined,
): T | undefined {
    const raw = tag.attr(key);
    if (raw === undefined) return undefined;
    const result = trimXmlWs(raw) === raw.trim() ? parse(raw) : undefined;
    return result ?? invalid(path, `Invalid ${key} on <${tag.name}>`);
}

function readInputCell(r: XmlReader, tag: XmlStartTag, path: string): ScenarioInputCell {
    const ref = required(tag, 'r', path);
    if (!parseCellRef(ref)) {
        throw new XlsxError('INVALID_CELL_REF', `Invalid r on <inputCells> in ${path}`, {
            path,
            cellRef: ref,
        });
    }
    const val = decodeXstring(required(tag, 'val', path));
    const deleted = optional(tag, 'deleted', path, parseXmlBoolean);
    const undone = optional(tag, 'undone', path, parseXmlBoolean);
    const numFmtId = optional(tag, 'numFmtId', path, parseUnsignedInt);
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace))
            invalid(path, `Unexpected <${child.name}> in <inputCells>`);
    });
    return { r: ref, val, deleted, undone, numFmtId };
}

function readScenario(r: XmlReader, tag: XmlStartTag, path: string, name: string): Scenario {
    const count = optional(tag, 'count', path, parseUnsignedInt);
    const locked = optional(tag, 'locked', path, parseXmlBoolean);
    const hidden = optional(tag, 'hidden', path, parseXmlBoolean);
    const user = tag.attr('user');
    const comment = tag.attr('comment');
    const inputCells: ScenarioInputCell[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'inputCells') invalid(path, `Unexpected <${child.name}> in <scenario>`);
        inputCells.push(readInputCell(r, child, path));
    });
    if (!inputCells.length) invalid(path, 'Missing <inputCells> in <scenario>');
    return {
        name,
        locked,
        hidden,
        count,
        user: user === undefined ? undefined : decodeXstring(user),
        comment: comment === undefined ? undefined : decodeXstring(comment),
        inputCells,
    };
}

export function readScenarios(r: XmlReader, tag: XmlStartTag, ctx: PartParseContext): Scenarios {
    const path = ctx.path;
    const current = optional(tag, 'current', path, parseUnsignedInt);
    const show = optional(tag, 'show', path, parseUnsignedInt);
    const sqref = tag.attr('sqref');
    // ST_Sqref 没有最小项数限制，显式空列表也保留原文。
    if (sqref !== undefined && trimXmlWs(sqref) !== '') {
        if (/[^\S \t\r\n]/.test(sqref)) {
            throw new XlsxError('INVALID_CELL_REF', `Invalid sqref on <scenarios> in ${path}`, {
                path,
                cellRef: sqref,
            });
        }
        validateWorksheetSqref(sqref, tag.name, ctx);
    }
    const items: Scenario[] = [];
    const names = new Set<string>();
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'scenario') invalid(path, `Unexpected <${child.name}> in <scenarios>`);
        const name = decodeXstring(required(child, 'name', path));
        if (names.has(name)) invalid(path, 'Duplicate <scenario> name');
        names.add(name);
        items.push(readScenario(r, child, path, name));
    });
    if (!items.length) invalid(path, 'Missing <scenario> in <scenarios>');
    return { current, show, sqref, items };
}
