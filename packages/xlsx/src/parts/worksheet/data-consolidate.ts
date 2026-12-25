import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseWorksheetRange } from '../../common/cell-ref.js';
import { SPREADSHEET_STRICT_NS, getRelTagAttr, isSpreadsheetNs } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { warnWorksheetRef } from './ref.js';

const functions = [
    'average',
    'count',
    'countNums',
    'max',
    'min',
    'product',
    'stdDev',
    'stdDevp',
    'sum',
    'var',
    'varp',
] as const;

/**
 * 合并计算的汇总函数（ECMA-376 Part 1 §18.18.17）。
 * @public
 */
export type DataConsolidateFunction = (typeof functions)[number];

/**
 * 合并计算的单个来源（§18.3.1.30）。外部来源的 rId 属于工作表的关系表。
 * @public
 */
export type DataRef =
    | {
          readonly name: string;
          readonly sheet: undefined;
          readonly ref: undefined;
          readonly rId: string | undefined;
      }
    | {
          readonly name: undefined;
          readonly sheet: string;
          readonly ref: string;
          readonly rId: string | undefined;
      };

/**
 * 合并计算的来源集合（§18.3.1.31）。count 保留声明值。
 * @public
 */
export interface DataRefs {
    readonly count: number | undefined;
    readonly items: readonly DataRef[];
}

/**
 * 工作表的合并计算声明（§18.3.1.29）。Transitional 的 leftLabels 与 startLabels 分别保留。
 * @public
 */
export interface DataConsolidate {
    readonly function: DataConsolidateFunction | undefined;
    readonly startLabels: boolean | undefined;
    readonly leftLabels: boolean | undefined;
    readonly topLabels: boolean | undefined;
    readonly link: boolean | undefined;
    readonly dataRefs: DataRefs | undefined;
}

function invalid(path: string, message: string) {
    return new XlsxError('INVALID_WORKSHEET', `${message} in ${path}`, { path });
}

export function readDataConsolidate(
    r: XmlReader,
    tag: XmlStartTag,
    ctx: PartParseContext,
): DataConsolidate {
    const path = ctx.path;
    const raw = tag.attr('function');
    const fn = functions.find((value) => value === raw);
    if (raw !== undefined && fn === undefined)
        throw invalid(path, 'Invalid function on <dataConsolidate>');
    if (tag.namespace === SPREADSHEET_STRICT_NS && tag.attr('leftLabels') !== undefined) {
        throw invalid(path, 'Unexpected leftLabels on Strict <dataConsolidate>');
    }
    function flag(name: string) {
        const value = tag.attr(name);
        if (value === undefined) return undefined;
        const parsed = parseXmlBoolean(value);
        if (parsed === undefined || trimXmlWs(value) !== value.trim()) {
            throw invalid(path, `Invalid ${name} on <dataConsolidate>`);
        }
        return parsed;
    }
    let dataRefs: DataRefs | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'dataRefs' || dataRefs !== undefined) {
            throw invalid(path, `Unexpected <${child.name}> in <dataConsolidate>`);
        }
        dataRefs = readDataRefs(r, child, ctx);
    });
    return {
        function: fn,
        startLabels: flag('startLabels'),
        leftLabels: flag('leftLabels'),
        topLabels: flag('topLabels'),
        link: flag('link'),
        dataRefs,
    };
}

function readDataRefs(r: XmlReader, tag: XmlStartTag, ctx: PartParseContext): DataRefs {
    const path = ctx.path;
    const raw = tag.attr('count');
    const count = raw === undefined ? undefined : parseUnsignedInt(raw);
    if (raw !== undefined && (count === undefined || trimXmlWs(raw) !== raw.trim())) {
        throw invalid(path, 'Invalid count on <dataRefs>');
    }
    const items: DataRef[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'dataRef')
            throw invalid(path, `Unexpected <${child.name}> in <dataRefs>`);
        items.push(readDataRef(child, ctx));
        r.readChildren((nested) => {
            if (isSpreadsheetNs(nested.namespace))
                throw invalid(path, `Unexpected <${nested.name}> in <dataRef>`);
        });
    });
    return { count, items };
}

function readDataRef(tag: XmlStartTag, ctx: PartParseContext): DataRef {
    const path = ctx.path;
    const name = tag.attr('name');
    const sheet = tag.attr('sheet');
    const ref = tag.attr('ref');
    const rId = getRelTagAttr(tag, 'id');
    if (rId !== undefined && !rId.trim()) throw invalid(path, 'Empty r:id on <dataRef>');
    if (name !== undefined && sheet === undefined && ref === undefined) {
        return { name: decodeXstring(name), sheet, ref, rId };
    }
    if (name !== undefined || sheet === undefined || ref === undefined) {
        throw invalid(path, '<dataRef> requires either name or both sheet and ref');
    }
    const parsed = parseWorksheetRange(ref);
    if (!parsed) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid ref ${JSON.stringify(ref)} on <dataRef> in ${path}`,
            { path, cellRef: ref },
        );
    }
    if (parsed.form === 'wholeRow' || parsed.form === 'wholeColumn')
        warnWorksheetRef(ctx, tag.name, 'ref', ref);
    return { name, sheet: decodeXstring(sheet), ref, rId };
}
