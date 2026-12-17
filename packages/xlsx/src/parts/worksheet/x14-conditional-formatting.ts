import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseSqref } from '../../common/cell-ref.js';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseSignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readStyleColor } from '../styles/color.js';
import type { StyleColor } from '../styles/color.js';
import { readDxf } from '../styles/dxfs.js';
import type { Dxf } from '../styles/dxfs.js';
import {
    CFVO_TYPES,
    parseOptionalBool,
    parseOptionalEnum,
    parseOptionalUint,
    readCfRuleAttributes,
} from './conditional-formatting.js';
import type { CfRule, CfvoType } from './conditional-formatting.js';
import { X14, XM, invalid, parseGuid, readXmSqref } from './x14-common.js';

import type { XmSqref } from './x14-common.js';

/**
 * 工作表根级条件格式扩展（[MS-XLSX] §2.6.1）。
 * @public
 */
export interface X14ConditionalFormattingsExtension {
    readonly type: 'conditionalFormattings';
    readonly uri: string;
    readonly conditionalFormattings: readonly X14ConditionalFormatting[];
}

/**
 * x14 条件格式区域（[MS-XLSX] §2.6.2）。
 * @public
 */
export interface X14ConditionalFormatting {
    readonly pivot: boolean | undefined;
    readonly sqref: XmSqref | undefined;
    readonly cfRules: readonly X14CfRule[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * x14 条件格式规则（[MS-XLSX] §2.6.27）。保留扩展独立声明的 id 与 priority。
 * @public
 */
export interface X14CfRule
    extends Omit<
        CfRule,
        'priority' | 'dxfId' | 'extLst' | 'colorScale' | 'iconSet' | 'dataBar' | 'formulas'
    > {
    readonly id: string | undefined;
    readonly priority: number | undefined;
    readonly activePresent: boolean | undefined;
    readonly f: readonly string[];
    readonly dataBar: X14DataBar | undefined;
    /** 规则直接携带的差量格式，与标准规则的 dxfId 分开读取。 */
    readonly dxf: Dxf | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * x14 数据条阈值。公式来自 xm:f（[MS-XLSX] §2.6.26）。
 * @public
 */
export interface X14Cfvo {
    readonly type: CfvoType | 'autoMin' | 'autoMax';
    readonly f: string | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * x14 数据条（[MS-XLSX] §2.6.30），只包含扩展自身的声明。
 * @public
 */
export interface X14DataBar {
    readonly cfvos: readonly X14Cfvo[];
    readonly minLength: number | undefined;
    readonly maxLength: number | undefined;
    readonly showValue: boolean | undefined;
    readonly border: boolean | undefined;
    readonly gradient: boolean | undefined;
    readonly direction: 'context' | 'leftToRight' | 'rightToLeft' | undefined;
    readonly negativeBarColorSameAsPositive: boolean | undefined;
    readonly negativeBarBorderColorSameAsPositive: boolean | undefined;
    readonly axisPosition: 'automatic' | 'middle' | 'none' | undefined;
    readonly fillColor: StyleColor | undefined;
    readonly borderColor: StyleColor | undefined;
    readonly negativeFillColor: StyleColor | undefined;
    readonly negativeBorderColor: StyleColor | undefined;
    readonly axisColor: StyleColor | undefined;
}

const DIRECTIONS = new Set(['context', 'leftToRight', 'rightToLeft']);
const AXES = new Set(['automatic', 'middle', 'none']);
const THRESHOLDS = new Set([...CFVO_TYPES, 'autoMin', 'autoMax']);
const COLORS = [
    'fillColor',
    'borderColor',
    'negativeFillColor',
    'negativeBorderColor',
    'axisColor',
] as const;

export function readX14ConditionalFormattings(
    r: XmlReader,
    uri: string,
    path: string,
): X14ConditionalFormattingsExtension {
    const conditionalFormattings: X14ConditionalFormatting[] = [];
    r.readChildren((child) => {
        if (child.namespace !== X14 || child.name !== 'conditionalFormatting') {
            throw invalid(path, 'Expected x14:conditionalFormatting');
        }
        conditionalFormattings.push(readFormatting(r, child, path));
    });
    if (!conditionalFormattings.length) throw invalid(path, 'Empty x14:conditionalFormattings');
    return { type: 'conditionalFormattings', uri, conditionalFormattings };
}

function readFormatting(r: XmlReader, tag: XmlStartTag, path: string): X14ConditionalFormatting {
    const pivot = parseOptionalBool(tag.attr('pivot'), tag.name, 'pivot', path);
    let sqref: XmSqref | undefined;
    const cfRules: X14CfRule[] = [];
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!extLst && child.namespace === X14 && child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_WORKSHEET', path);
            return;
        }
        if (extLst || sqref !== undefined)
            throw invalid(path, 'Misordered x14:conditionalFormatting child');
        if (child.namespace === XM && child.name === 'sqref') {
            sqref = readXmSqref(r, child, path);
            if (!parseSqref(sqref.text))
                throw new XlsxError('INVALID_CELL_REF', `Invalid xm:sqref in ${path}`, {
                    path,
                    cellRef: sqref.text,
                });
        } else if (child.namespace === X14 && child.name === 'cfRule') {
            cfRules.push(readRule(r, child, path));
        } else {
            throw invalid(path, `Unexpected <${child.name}> in x14:conditionalFormatting`);
        }
    });
    return { pivot, sqref, cfRules, extLst: extLst ?? [] };
}

function readRule(r: XmlReader, tag: XmlStartTag, path: string): X14CfRule {
    const attrs = readCfRuleAttributes(tag, path);
    const rawPriority = tag.attr('priority');
    const priority = rawPriority === undefined ? undefined : parseSignedInt(rawPriority);
    if (rawPriority !== undefined && (priority === undefined || priority < 1)) {
        throw invalid(path, 'Invalid x14:cfRule priority');
    }
    const rawId = tag.attr('id');
    const id = rawId === undefined ? undefined : parseGuid(rawId, path, 'x14:cfRule id');
    const activePresent = parseOptionalBool(
        tag.attr('activePresent'),
        tag.name,
        'activePresent',
        path,
    );
    const f: string[] = [];
    let dataBar: X14DataBar | undefined;
    let dxf: Dxf | undefined;
    let extLst: readonly UnknownExtension[] = [];
    let stage = 0;
    r.readChildren((child) => {
        if (child.namespace === XM && child.name === 'f') {
            if (stage || f.length === 3) throw invalid(path, 'Unexpected xm:f in x14:cfRule');
            f.push(decodeXstring(r.readText()));
            return;
        }
        // 未建模的子树可在所属工作表的 XML Tree 中检查。
        const next = ['colorScale', 'dataBar', 'iconSet', 'dxf', 'extLst'].indexOf(child.name) + 1;
        if (child.namespace !== X14 || next <= stage)
            throw invalid(path, `Unexpected <${child.name}> in x14:cfRule`);
        if (child.name === 'dxf') {
            if (
                priority === undefined ||
                stage !== 0 ||
                attrs.type === 'colorScale' ||
                attrs.type === 'dataBar' ||
                attrs.type === 'iconSet'
            )
                throw invalid(path, 'Unexpected x14:dxf in x14:cfRule');
            dxf = readInlineDxf(r, path);
        } else if (child.name === 'dataBar') {
            if (attrs.type !== 'dataBar')
                throw invalid(path, 'Unexpected x14:dataBar in x14:cfRule');
            dataBar = readDataBar(r, child, path, priority !== undefined);
        } else if (child.name === 'extLst')
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_WORKSHEET', path);
        stage = next;
    });
    if ((attrs.type === 'dataBar' || priority === undefined) && !dataBar) {
        throw invalid(path, 'Missing x14:dataBar in x14:cfRule');
    }
    return { ...attrs, id, priority, activePresent, f, dataBar, dxf, extLst };
}

function readInlineDxf(r: XmlReader, path: string): Dxf {
    try {
        return readDxf(r, path, 'cfRule');
    } catch (cause) {
        if (!(cause instanceof XlsxError) || cause.code !== 'INVALID_STYLES') throw cause;
        throw new XlsxError('INVALID_WORKSHEET', `Invalid x14:dxf: ${cause.message}`, {
            path,
            cause,
        });
    }
}

function readDataBar(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    independent: boolean,
): X14DataBar {
    const bool = (name: string) => parseOptionalBool(tag.attr(name), tag.name, name, path);
    const minLength = parseOptionalUint(tag.attr('minLength'), tag.name, 'minLength', path);
    const maxLength = parseOptionalUint(tag.attr('maxLength'), tag.name, 'maxLength', path);
    if ((minLength ?? 10) > (maxLength ?? 90) || (maxLength ?? 90) > 100) {
        throw invalid(path, 'Invalid x14:dataBar lengths');
    }
    const cfvos: X14Cfvo[] = [];
    const colors: Record<string, StyleColor | undefined> = {};
    let last = -1;
    r.readChildren((child) => {
        if (child.namespace !== X14) throw invalid(path, 'Unexpected namespace in x14:dataBar');
        if (child.name === 'cfvo') {
            if (cfvos.length === 2) throw invalid(path, 'Too many x14:cfvo elements');
            cfvos.push(readThreshold(r, child, path, cfvos.length));
            return;
        }
        const index = COLORS.findIndex((name) => name === child.name);
        if (cfvos.length !== 2 || index <= last)
            throw invalid(path, `Unexpected <${child.name}> in x14:dataBar`);
        last = index;
        colors[child.name] = readStyleColor(child, path, 'INVALID_WORKSHEET');
    });
    if (cfvos.length !== 2) throw invalid(path, 'Expected two x14:cfvo elements');
    const border = bool('border');
    const negativeBarColorSameAsPositive = bool('negativeBarColorSameAsPositive');
    const negativeBarBorderColorSameAsPositive = bool('negativeBarBorderColorSameAsPositive');
    const axisPosition = parseOptionalEnum<X14DataBar['axisPosition'] & string>(
        tag.attr('axisPosition'),
        AXES,
        tag.name,
        'axisPosition',
        path,
    );
    // §2.6.30 的默认值只用于判定各颜色节点是否应出现。
    const required = {
        fillColor: independent,
        borderColor: border === true,
        negativeFillColor: !negativeBarColorSameAsPositive,
        negativeBorderColor: border === true && negativeBarBorderColorSameAsPositive === false,
        axisColor: axisPosition !== 'none',
    };
    for (const color of COLORS) {
        if (required[color] !== (colors[color] !== undefined)) {
            throw invalid(
                path,
                `Expected x14:${color} to be ${required[color] ? 'present' : 'absent'} in x14:dataBar`,
            );
        }
    }
    return {
        cfvos,
        minLength,
        maxLength,
        showValue: bool('showValue'),
        border,
        gradient: bool('gradient'),
        direction: parseOptionalEnum(
            tag.attr('direction'),
            DIRECTIONS,
            tag.name,
            'direction',
            path,
        ),
        negativeBarColorSameAsPositive,
        negativeBarBorderColorSameAsPositive,
        axisPosition,
        fillColor: colors.fillColor,
        borderColor: colors.borderColor,
        negativeFillColor: colors.negativeFillColor,
        negativeBorderColor: colors.negativeBorderColor,
        axisColor: colors.axisColor,
    };
}

function readThreshold(r: XmlReader, tag: XmlStartTag, path: string, index: number): X14Cfvo {
    const type = parseOptionalEnum<X14Cfvo['type']>(
        tag.attr('type'),
        THRESHOLDS,
        tag.name,
        'type',
        path,
    );
    const min = type === 'min' || type === 'autoMin';
    const max = type === 'max' || type === 'autoMax';
    if (!type || (index === 0 ? max : min) || tag.attr('gte') !== undefined) {
        throw invalid(path, 'Invalid x14:dataBar threshold');
    }
    let f: string | undefined;
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!extLst && child.namespace === X14 && child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_WORKSHEET', path);
        } else if (
            !extLst &&
            !min &&
            !max &&
            f === undefined &&
            child.namespace === XM &&
            child.name === 'f'
        ) {
            f = decodeXstring(r.readText());
        } else {
            throw invalid(path, 'Unexpected child in x14:cfvo');
        }
    });
    return { type, f, extLst: extLst ?? [] };
}
