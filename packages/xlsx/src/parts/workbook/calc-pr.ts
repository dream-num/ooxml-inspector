import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作簿重算模式枚举（`ST_CalcMode`，ECMA-376 Part 1 §18.18.4）。
 * @public
 */
export type CalcMode = 'manual' | 'auto' | 'autoNoTable';

/**
 * 工作簿引用样式枚举（`ST_RefMode`，ECMA-376 Part 1 §18.18.64）。
 * @public
 */
export type RefMode = 'A1' | 'R1C1';

/**
 * 工作簿计算属性（对应 `<calcPr>`，ECMA-376 Part 1 §18.2.2）。
 * @public
 */
export interface CalcPr {
    readonly calcId: number | undefined;
    readonly calcMode: CalcMode | undefined;
    readonly fullCalcOnLoad: boolean | undefined;
    readonly refMode: RefMode | undefined;
    readonly iterate: boolean | undefined;
    readonly iterateCount: number | undefined;
    readonly iterateDelta: number | undefined;
    readonly fullPrecision: boolean | undefined;
    readonly calcCompleted: boolean | undefined;
    readonly calcOnSave: boolean | undefined;
    readonly concurrentCalc: boolean | undefined;
    readonly concurrentManualCount: number | undefined;
    readonly forceFullCalc: boolean | undefined;
}

const CALC_MODES = new Set<string>(['manual', 'auto', 'autoNoTable']);
const REF_MODES = new Set<string>(['A1', 'R1C1']);

/**
 * 读取 `<calcPr>` 元素属性。
 */
export function readCalcPr(tag: XmlStartTag, partPath: string): CalcPr {
    const rawCalcMode = tag.attr('calcMode');
    let calcMode: CalcMode | undefined;
    if (rawCalcMode !== undefined) {
        if (!CALC_MODES.has(rawCalcMode)) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid calcMode ${JSON.stringify(rawCalcMode)} on <calcPr> in ${partPath}`,
                { path: partPath },
            );
        }
        calcMode = rawCalcMode as CalcMode;
    }

    const rawRefMode = tag.attr('refMode');
    let refMode: RefMode | undefined;
    if (rawRefMode !== undefined) {
        if (!REF_MODES.has(rawRefMode)) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid refMode ${JSON.stringify(rawRefMode)} on <calcPr> in ${partPath}`,
                { path: partPath },
            );
        }
        refMode = rawRefMode as RefMode;
    }

    const rawIterateDelta = tag.attr('iterateDelta');
    let iterateDelta: number | undefined;
    if (rawIterateDelta !== undefined) {
        iterateDelta = parseXmlDouble(rawIterateDelta);
        if (iterateDelta === undefined) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid iterateDelta ${JSON.stringify(rawIterateDelta)} on <calcPr> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    return {
        calcId: parseOptionalUint(tag.attr('calcId'), 'calcId', partPath),
        calcMode,
        fullCalcOnLoad: parseOptionalBool(tag.attr('fullCalcOnLoad'), 'fullCalcOnLoad', partPath),
        refMode,
        iterate: parseOptionalBool(tag.attr('iterate'), 'iterate', partPath),
        iterateCount: parseOptionalUint(tag.attr('iterateCount'), 'iterateCount', partPath),
        iterateDelta,
        fullPrecision: parseOptionalBool(tag.attr('fullPrecision'), 'fullPrecision', partPath),
        calcCompleted: parseOptionalBool(tag.attr('calcCompleted'), 'calcCompleted', partPath),
        calcOnSave: parseOptionalBool(tag.attr('calcOnSave'), 'calcOnSave', partPath),
        concurrentCalc: parseOptionalBool(tag.attr('concurrentCalc'), 'concurrentCalc', partPath),
        concurrentManualCount: parseOptionalUint(
            tag.attr('concurrentManualCount'),
            'concurrentManualCount',
            partPath,
        ),
        forceFullCalc: parseOptionalBool(tag.attr('forceFullCalc'), 'forceFullCalc', partPath),
    };
}

function parseOptionalUint(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <calcPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <calcPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
