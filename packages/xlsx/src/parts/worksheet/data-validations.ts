import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseSqref } from '../../common/cell-ref.js';
import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readRevisionUid } from '../shared/revision-uid.js';

/**
 * 数据验证类型枚举（`ST_DataValidationType`，ECMA-376 Part 1 §18.18.21）。
 * @public
 */
export type DataValidationType =
    | 'none'
    | 'whole'
    | 'decimal'
    | 'list'
    | 'date'
    | 'time'
    | 'textLength'
    | 'custom';

/**
 * 数据验证运算符枚举（`ST_DataValidationOperator`，ECMA-376 Part 1 §18.18.20）。
 * @public
 */
export type DataValidationOperator =
    | 'between'
    | 'notBetween'
    | 'equal'
    | 'notEqual'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'greaterThan'
    | 'greaterThanOrEqual';

/**
 * 数据验证错误提示样式枚举（`ST_DataValidationErrorStyle`，ECMA-376 Part 1 §18.18.18）。
 * @public
 */
export type DataValidationErrorStyle = 'stop' | 'warning' | 'information';

/**
 * 数据验证输入法模式枚举（`ST_DataValidationImeMode`，ECMA-376 Part 1 §18.18.19）。
 * @public
 */
export type DataValidationImeMode =
    | 'noControl'
    | 'off'
    | 'on'
    | 'disabled'
    | 'hiragana'
    | 'fullKatakana'
    | 'halfKatakana'
    | 'fullAlpha'
    | 'halfAlpha'
    | 'fullHangul'
    | 'halfHangul';

/**
 * 单条数据验证规则（对应 `<dataValidation>`，ECMA-376 Part 1 §18.3.1.32）。
 * @public
 */
export interface DataValidation {
    /** 当前规则的修订标识（xr:uid）。 */
    readonly uid: string | undefined;
    readonly sqref: string;
    readonly type: DataValidationType | undefined;
    readonly errorStyle: DataValidationErrorStyle | undefined;
    readonly imeMode: DataValidationImeMode | undefined;
    readonly operator: DataValidationOperator | undefined;
    readonly allowBlank: boolean | undefined;
    readonly showDropDown: boolean | undefined;
    readonly showInputMessage: boolean | undefined;
    readonly showErrorMessage: boolean | undefined;
    readonly errorTitle: string | undefined;
    readonly error: string | undefined;
    readonly promptTitle: string | undefined;
    readonly prompt: string | undefined;
    readonly formula1: string | undefined;
    readonly formula2: string | undefined;
}

/**
 * 工作表数据验证容器（对应 `<dataValidations>`，ECMA-376 Part 1 §18.3.1.33）。
 * @public
 */
export interface DataValidations {
    /** 声明的标准规则条数，实际条数见 dataValidations.length。 */
    readonly count: number | undefined;
    readonly disablePrompts: boolean | undefined;
    readonly xWindow: number | undefined;
    readonly yWindow: number | undefined;
    readonly dataValidations: readonly DataValidation[];
}

const DV_TYPES = new Set<string>([
    'none',
    'whole',
    'decimal',
    'list',
    'date',
    'time',
    'textLength',
    'custom',
]);
const DV_OPERATORS = new Set<string>([
    'between',
    'notBetween',
    'equal',
    'notEqual',
    'lessThan',
    'lessThanOrEqual',
    'greaterThan',
    'greaterThanOrEqual',
]);
const DV_ERROR_STYLES = new Set<string>(['stop', 'warning', 'information']);
const DV_IME_MODES = new Set<string>([
    'noControl',
    'off',
    'on',
    'disabled',
    'hiragana',
    'fullKatakana',
    'halfKatakana',
    'fullAlpha',
    'halfAlpha',
    'fullHangul',
    'halfHangul',
]);

/**
 * 流式读取 `<dataValidations>` 容器节点。
 */
export function readDataValidations(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
): DataValidations {
    const attrs = readDataValidationsAttributes(tag, partPath);
    const dataValidations: DataValidation[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'dataValidation')) {
            return;
        }
        dataValidations.push(readDataValidation(r, child, partPath));
    });

    if (dataValidations.length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<dataValidations> requires at least one <dataValidation> child in ${partPath}`,
            { path: partPath },
        );
    }

    return { ...attrs, dataValidations };
}

function readDataValidation(r: XmlReader, tag: XmlStartTag, partPath: string): DataValidation {
    const sqref = validateSqref(tag.attr('sqref'), partPath);

    let formula1: string | undefined;
    let formula2: string | undefined;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        switch (child.name) {
            case 'formula1':
                if (formula1 !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Duplicate <formula1> inside <dataValidation> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (formula2 !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Invalid element order: <formula1> must precede <formula2> inside <dataValidation> in ${partPath}`,
                        { path: partPath },
                    );
                }
                formula1 = decodeXstring(r.readText());
                break;
            case 'formula2':
                if (formula2 !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Duplicate <formula2> inside <dataValidation> in ${partPath}`,
                        { path: partPath },
                    );
                }
                formula2 = decodeXstring(r.readText());
                break;
        }
    });

    return {
        sqref,
        ...readDataValidationAttributes(tag, partPath),
        formula1,
        formula2,
    };
}

export function validateSqref(sqref: string | undefined, partPath: string): string {
    if (sqref === undefined || sqref.trim().length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing or empty sqref on <dataValidation> in ${partPath}`,
            { path: partPath },
        );
    }
    if (parseSqref(sqref) === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid sqref ${JSON.stringify(sqref)} on <dataValidation> in ${partPath}`,
            { path: partPath, cellRef: sqref },
        );
    }

    return sqref;
}

export function readDataValidationsAttributes(tag: XmlStartTag, partPath: string) {
    return {
        count: parseOptionalUint(tag.attr('count'), 'count', partPath),
        disablePrompts: parseOptionalBool(
            tag.attr('disablePrompts'),
            'dataValidations',
            'disablePrompts',
            partPath,
        ),
        xWindow: parseOptionalUint(tag.attr('xWindow'), 'xWindow', partPath),
        yWindow: parseOptionalUint(tag.attr('yWindow'), 'yWindow', partPath),
    };
}

export function readDataValidationAttributes(tag: XmlStartTag, partPath: string) {
    return {
        uid: readRevisionUid(tag, partPath, 'INVALID_WORKSHEET'),
        type: parseOptionalEnum<DataValidationType>(tag.attr('type'), DV_TYPES, 'type', partPath),
        errorStyle: parseOptionalEnum<DataValidationErrorStyle>(
            tag.attr('errorStyle'),
            DV_ERROR_STYLES,
            'errorStyle',
            partPath,
        ),
        imeMode: parseOptionalEnum<DataValidationImeMode>(
            tag.attr('imeMode'),
            DV_IME_MODES,
            'imeMode',
            partPath,
        ),
        operator: parseOptionalEnum<DataValidationOperator>(
            tag.attr('operator'),
            DV_OPERATORS,
            'operator',
            partPath,
        ),
        allowBlank: parseOptionalBool(
            tag.attr('allowBlank'),
            'dataValidation',
            'allowBlank',
            partPath,
        ),
        showDropDown: parseOptionalBool(
            tag.attr('showDropDown'),
            'dataValidation',
            'showDropDown',
            partPath,
        ),
        showInputMessage: parseOptionalBool(
            tag.attr('showInputMessage'),
            'dataValidation',
            'showInputMessage',
            partPath,
        ),
        showErrorMessage: parseOptionalBool(
            tag.attr('showErrorMessage'),
            'dataValidation',
            'showErrorMessage',
            partPath,
        ),
        errorTitle: decodeOptionalXstring(tag.attr('errorTitle')),
        error: decodeOptionalXstring(tag.attr('error')),
        promptTitle: decodeOptionalXstring(tag.attr('promptTitle')),
        prompt: decodeOptionalXstring(tag.attr('prompt')),
    };
}

function decodeOptionalXstring(raw: string | undefined): string | undefined {
    return raw !== undefined ? decodeXstring(raw) : undefined;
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
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <dataValidations> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalBool(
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

function parseOptionalEnum<T extends string>(
    raw: string | undefined,
    allowed: ReadonlySet<string>,
    attrName: string,
    partPath: string,
): T | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (!allowed.has(raw)) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <dataValidation> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw as T;
}
