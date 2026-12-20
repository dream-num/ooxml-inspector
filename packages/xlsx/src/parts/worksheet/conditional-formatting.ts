import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseLenientSqref } from '../../common/cell-ref.js';
import { isSpreadsheetNs } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseSignedInt, parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst, readWithExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readStyleColor } from '../styles/color.js';
import type { StyleColor } from '../styles/color.js';
import { ICON_SET_TYPES } from './auto-filter.js';
import type { IconSetType } from './auto-filter.js';
import { X14, invalid, parseGuid, readSingleChild } from './x14-common.js';

const CF_RULE_ID_URI = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';

/**
 * 条件格式规则类型枚举（`ST_CfType`，ECMA-376 Part 1 §18.18.12）。
 * @public
 */
export type CfType =
    | 'expression'
    | 'cellIs'
    | 'colorScale'
    | 'dataBar'
    | 'iconSet'
    | 'top10'
    | 'uniqueValues'
    | 'duplicateValues'
    | 'containsText'
    | 'notContainsText'
    | 'beginsWith'
    | 'endsWith'
    | 'containsBlanks'
    | 'notContainsBlanks'
    | 'containsErrors'
    | 'notContainsErrors'
    | 'timePeriod'
    | 'aboveAverage';

/**
 * 条件格式比较运算符枚举（`ST_ConditionalFormattingOperator`，ECMA-376 Part 1 §18.18.15）。
 * @public
 */
export type ConditionalFormattingOperator =
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'equal'
    | 'notEqual'
    | 'greaterThanOrEqual'
    | 'greaterThan'
    | 'between'
    | 'notBetween'
    | 'containsText'
    | 'notContains'
    | 'beginsWith'
    | 'endsWith';

/**
 * 条件格式时间周期枚举（`ST_TimePeriod`，ECMA-376 Part 1 §18.18.82）。
 * @public
 */
export type TimePeriod =
    | 'today'
    | 'yesterday'
    | 'tomorrow'
    | 'last7Days'
    | 'thisMonth'
    | 'lastMonth'
    | 'nextMonth'
    | 'thisWeek'
    | 'lastWeek'
    | 'nextWeek';

/**
 * 条件格式阈值对象类型枚举（`ST_CfvoType`，ECMA-376 Part 1 §18.18.13）。
 * @public
 */
export type CfvoType = 'num' | 'percent' | 'max' | 'min' | 'formula' | 'percentile';

/**
 * 条件格式阈值节点（对应 `<cfvo>`，ECMA-376 Part 1 §18.3.1.11）。
 * @public
 */
export interface Cfvo {
    readonly type: CfvoType;
    readonly val: string | undefined;
    readonly gte: boolean | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 色阶规则（对应 `<colorScale>`，ECMA-376 Part 1 §18.3.1.16）。
 * @public
 */
export interface ColorScale {
    readonly cfvos: readonly Cfvo[];
    readonly colors: readonly StyleColor[];
}

/**
 * 数据条规则（对应 `<dataBar>`，ECMA-376 Part 1 §18.3.1.28）。
 * @public
 */
export interface DataBar {
    readonly minLength: number | undefined;
    readonly maxLength: number | undefined;
    readonly showValue: boolean | undefined;
    readonly cfvos: readonly Cfvo[];
    readonly color: StyleColor;
}

/**
 * 图标集规则（对应 `<iconSet>`，ECMA-376 Part 1 §18.3.1.49）。
 * @public
 */
export interface IconSet {
    readonly iconSet: IconSetType | undefined;
    readonly showValue: boolean | undefined;
    readonly percent: boolean | undefined;
    readonly reverse: boolean | undefined;
    readonly cfvos: readonly Cfvo[];
}

/**
 * 标准条件格式规则的 x14 关联 ID 扩展（`{B025F937-C7B1-47D3-B67F-A62EFF666E3E}`，[MS-XLSX] §2.2.4.12）。
 * @public
 */
export interface X14CfRuleIdExtension {
    readonly type: 'cfRuleId';
    readonly uri: string;
    /** 保留 GUID 原始大小写，含小写字母时记录 INVALID_VALUE。 */
    readonly id: string;
}

/**
 * 标准条件格式规则的扩展。cfRuleId 保留 x14:id，未识别的扩展按原序保留。
 * @public
 */
export type CfRuleExtension = X14CfRuleIdExtension | UnknownExtension;

/**
 * 单条条件格式规则（对应 `<cfRule>`，ECMA-376 Part 1 §18.3.1.10）。
 * @public
 */
export interface CfRule {
    readonly extLst: readonly CfRuleExtension[];
    readonly priority: number;
    readonly type: CfType | undefined;
    readonly dxfId: number | undefined;
    readonly stopIfTrue: boolean | undefined;
    readonly aboveAverage: boolean | undefined;
    readonly percent: boolean | undefined;
    readonly bottom: boolean | undefined;
    readonly operator: ConditionalFormattingOperator | undefined;
    readonly text: string | undefined;
    readonly timePeriod: TimePeriod | undefined;
    readonly rank: number | undefined;
    readonly stdDev: number | undefined;
    readonly equalAverage: boolean | undefined;
    readonly formulas: readonly string[];
    readonly colorScale: ColorScale | undefined;
    readonly dataBar: DataBar | undefined;
    readonly iconSet: IconSet | undefined;
}

/**
 * 条件格式区域块（对应 `<conditionalFormatting>`，ECMA-376 Part 1 §18.3.1.18）。
 * @public
 */
export interface ConditionalFormatting {
    readonly pivot: boolean | undefined;
    /** 区域列表原文，含绝对标记时保留并记录 INVALID_VALUE。 */
    readonly sqref: string | undefined;
    readonly cfRules: readonly CfRule[];
    readonly extLst: readonly UnknownExtension[];
}

const CF_TYPES = new Set<string>([
    'expression',
    'cellIs',
    'colorScale',
    'dataBar',
    'iconSet',
    'top10',
    'uniqueValues',
    'duplicateValues',
    'containsText',
    'notContainsText',
    'beginsWith',
    'endsWith',
    'containsBlanks',
    'notContainsBlanks',
    'containsErrors',
    'notContainsErrors',
    'timePeriod',
    'aboveAverage',
]);
const CF_OPERATORS = new Set<string>([
    'lessThan',
    'lessThanOrEqual',
    'equal',
    'notEqual',
    'greaterThanOrEqual',
    'greaterThan',
    'between',
    'notBetween',
    'containsText',
    'notContains',
    'beginsWith',
    'endsWith',
]);
const TIME_PERIODS = new Set<string>([
    'today',
    'yesterday',
    'tomorrow',
    'last7Days',
    'thisMonth',
    'lastMonth',
    'nextMonth',
    'thisWeek',
    'lastWeek',
    'nextWeek',
]);
export const CFVO_TYPES = new Set<string>([
    'num',
    'percent',
    'max',
    'min',
    'formula',
    'percentile',
]);

/**
 * 流式读取单个 `<conditionalFormatting>` 节点。
 */
export function readConditionalFormatting(
    r: XmlReader,
    tag: XmlStartTag,
    ctx: PartParseContext,
): ConditionalFormatting {
    const partPath = ctx.path;
    const rawSqref = tag.attr('sqref');
    if (rawSqref !== undefined) {
        const parsed = parseLenientSqref(rawSqref);
        if (parsed === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid sqref ${JSON.stringify(rawSqref)} on <conditionalFormatting> in ${partPath}`,
                { path: partPath, cellRef: rawSqref },
            );
        }
        if (parsed.hadAbsolute) {
            ctx.warn(
                'INVALID_VALUE',
                `Absolute cell reference ${JSON.stringify(rawSqref)} on <conditionalFormatting>/@sqref in ${partPath}`,
                { element: 'conditionalFormatting', attribute: 'sqref', rawValue: rawSqref },
            );
        }
    }

    const pivot = parseOptionalBool(tag.attr('pivot'), 'conditionalFormatting', 'pivot', partPath);

    const cfRules: CfRule[] = [];
    const extLst = readWithExtLst(r, partPath, 'INVALID_WORKSHEET', tag, (child) => {
        if (child.name !== 'cfRule') {
            return;
        }
        cfRules.push(readCfRule(r, child, ctx));
    });

    if (cfRules.length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<conditionalFormatting> requires at least one <cfRule> child in ${partPath}`,
            { path: partPath },
        );
    }

    return { pivot, sqref: rawSqref, cfRules, extLst };
}

function readCfRule(r: XmlReader, tag: XmlStartTag, ctx: PartParseContext): CfRule {
    const partPath = ctx.path;
    const rawPriority = tag.attr('priority');
    const priority = rawPriority !== undefined ? parseSignedInt(rawPriority) : undefined;
    if (priority === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid or missing priority ${JSON.stringify(rawPriority)} on <cfRule> in ${partPath}`,
            { path: partPath },
        );
    }

    const formulas: string[] = [];
    let colorScale: ColorScale | undefined;
    let dataBar: DataBar | undefined;
    let iconSet: IconSet | undefined;
    let extLst: readonly CfRuleExtension[] = [];
    let stage = 0;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        switch (child.name) {
            case 'formula':
                if (stage > 0) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Invalid element order for <formula> inside <cfRule> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (formulas.length >= 3) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Too many <formula> elements inside <cfRule> in ${partPath}`,
                        { path: partPath },
                    );
                }
                formulas.push(decodeXstring(r.readText()));
                break;
            case 'colorScale':
                if (colorScale !== undefined || stage > 1) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Duplicate or misordered <colorScale> inside <cfRule> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                colorScale = readColorScale(r, ctx);
                break;
            case 'dataBar':
                if (dataBar !== undefined || stage > 2) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Duplicate or misordered <dataBar> inside <cfRule> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                dataBar = readDataBar(r, child, ctx);
                break;
            case 'iconSet':
                if (iconSet !== undefined || stage > 3) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Duplicate or misordered <iconSet> inside <cfRule> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 4;
                iconSet = readIconSet(r, child, partPath);
                break;
            case 'extLst': {
                if (stage === 5) throw invalid(partPath, 'Duplicate extLst in cfRule');
                stage = 5;
                let hasId = false;
                extLst = readExtLst<CfRuleExtension>(
                    r,
                    isSpreadsheetNs,
                    'INVALID_WORKSHEET',
                    partPath,
                    (reader, _tag, uri) => {
                        if (uri?.toUpperCase() !== CF_RULE_ID_URI) return undefined;
                        if (hasId) throw invalid(partPath, 'Duplicate x14:id in cfRule');
                        hasId = true;
                        const id = readSingleChild(reader, X14, 'id', partPath, () =>
                            parseGuid(reader.readText(), ctx, 'x14:id'),
                        );
                        return { type: 'cfRuleId', uri, id };
                    },
                );
                break;
            }
        }
    });

    return {
        ...readCfRuleAttributes(tag, partPath),
        priority,
        dxfId: parseOptionalUint(tag.attr('dxfId'), 'cfRule', 'dxfId', partPath),
        formulas,
        colorScale,
        dataBar,
        iconSet,
        extLst,
    };
}

export function readCfRuleAttributes(tag: XmlStartTag, partPath: string) {
    const rawStdDev = tag.attr('stdDev');
    let stdDev: number | undefined;
    if (rawStdDev !== undefined) {
        stdDev = parseSignedInt(rawStdDev);
        if (stdDev === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid stdDev ${JSON.stringify(rawStdDev)} on <cfRule> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    return {
        type: parseOptionalEnum<CfType>(tag.attr('type'), CF_TYPES, 'cfRule', 'type', partPath),
        stopIfTrue: parseOptionalBool(tag.attr('stopIfTrue'), 'cfRule', 'stopIfTrue', partPath),
        aboveAverage: parseOptionalBool(
            tag.attr('aboveAverage'),
            'cfRule',
            'aboveAverage',
            partPath,
        ),
        percent: parseOptionalBool(tag.attr('percent'), 'cfRule', 'percent', partPath),
        bottom: parseOptionalBool(tag.attr('bottom'), 'cfRule', 'bottom', partPath),
        operator: parseOptionalEnum<ConditionalFormattingOperator>(
            tag.attr('operator'),
            CF_OPERATORS,
            'cfRule',
            'operator',
            partPath,
        ),
        text: tag.attr('text'),
        timePeriod: parseOptionalEnum<TimePeriod>(
            tag.attr('timePeriod'),
            TIME_PERIODS,
            'cfRule',
            'timePeriod',
            partPath,
        ),
        rank: parseOptionalUint(tag.attr('rank'), 'cfRule', 'rank', partPath),
        stdDev,
        equalAverage: parseOptionalBool(
            tag.attr('equalAverage'),
            'cfRule',
            'equalAverage',
            partPath,
        ),
    };
}

function readColorScale(r: XmlReader, ctx: PartParseContext): ColorScale {
    const partPath = ctx.path;
    const cfvos: Cfvo[] = [];
    const colors: StyleColor[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (child.name === 'cfvo') {
            if (colors.length > 0) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Invalid element order: <cfvo> must precede <color> inside <colorScale> in ${partPath}`,
                    { path: partPath },
                );
            }
            cfvos.push(readCfvo(r, child, partPath));
        } else if (child.name === 'color') {
            colors.push(readStyleColor(child, partPath, 'INVALID_WORKSHEET', undefined, ctx));
        }
    });
    if (cfvos.length < 2 || colors.length < 2) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<colorScale> requires at least 2 <cfvo> and 2 <color> children in ${partPath}`,
            { path: partPath },
        );
    }
    return { cfvos, colors };
}

function readDataBar(r: XmlReader, tag: XmlStartTag, ctx: PartParseContext): DataBar {
    const partPath = ctx.path;
    const cfvos: Cfvo[] = [];
    let color: StyleColor | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (child.name === 'cfvo') {
            if (color !== undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Invalid element order: <cfvo> must precede <color> inside <dataBar> in ${partPath}`,
                    { path: partPath },
                );
            }
            cfvos.push(readCfvo(r, child, partPath));
        } else if (child.name === 'color') {
            if (color !== undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Duplicate <color> inside <dataBar> in ${partPath}`,
                    { path: partPath },
                );
            }
            color = readStyleColor(child, partPath, 'INVALID_WORKSHEET', undefined, ctx);
        }
    });
    if (cfvos.length !== 2 || color === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<dataBar> requires exactly 2 <cfvo> and 1 <color> children in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        minLength: parseOptionalUint(tag.attr('minLength'), 'dataBar', 'minLength', partPath),
        maxLength: parseOptionalUint(tag.attr('maxLength'), 'dataBar', 'maxLength', partPath),
        showValue: parseOptionalBool(tag.attr('showValue'), 'dataBar', 'showValue', partPath),
        cfvos,
        color,
    };
}

function readIconSet(r: XmlReader, tag: XmlStartTag, partPath: string): IconSet {
    const cfvos: Cfvo[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace) || child.name !== 'cfvo') {
            return;
        }
        cfvos.push(readCfvo(r, child, partPath));
    });
    if (cfvos.length < 2) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<iconSet> requires at least 2 <cfvo> children in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        iconSet: parseOptionalEnum<IconSetType>(
            tag.attr('iconSet'),
            ICON_SET_TYPES,
            'iconSet',
            'iconSet',
            partPath,
        ),
        showValue: parseOptionalBool(tag.attr('showValue'), 'iconSet', 'showValue', partPath),
        percent: parseOptionalBool(tag.attr('percent'), 'iconSet', 'percent', partPath),
        reverse: parseOptionalBool(tag.attr('reverse'), 'iconSet', 'reverse', partPath),
        cfvos,
    };
}

function readCfvo(r: XmlReader, tag: XmlStartTag, partPath: string): Cfvo {
    const rawType = tag.attr('type');
    if (rawType === undefined || !CFVO_TYPES.has(rawType)) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid or missing type ${JSON.stringify(rawType)} on <cfvo> in ${partPath}`,
            { path: partPath },
        );
    }
    const rawVal = tag.attr('val');
    return {
        type: rawType as CfvoType,
        val: rawVal !== undefined ? decodeXstring(rawVal) : undefined,
        gte: parseOptionalBool(tag.attr('gte'), 'cfvo', 'gte', partPath),
        extLst: readWithExtLst(r, partPath, 'INVALID_WORKSHEET', tag),
    };
}

export function parseOptionalUint(
    raw: string | undefined,
    elementName: string,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

export function parseOptionalBool(
    raw: string | undefined,
    elementName: string,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

export function parseOptionalEnum<T extends string>(
    raw: string | undefined,
    allowed: ReadonlySet<string>,
    elementName: string,
    attrName: string,
    partPath: string,
): T | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (!allowed.has(raw)) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw as T;
}
