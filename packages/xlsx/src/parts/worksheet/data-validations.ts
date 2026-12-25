import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { X12AC_NS, isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { MC_NS, readAlternatives } from '../shared/mce.js';
import { readRevisionUid } from '../shared/revision-uid.js';
import { readWorksheetSqref } from './sqref.js';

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

/** 标准数据验证中直接声明或同一兼容性分支内的列表与公式。 @public */
export interface DataValidationFormulaBranch {
    /** `x12ac:list` 解码后的文本，保留引号，空元素为空串。 */
    readonly list: string | undefined;
    readonly formula1: string | undefined;
    readonly formula2: string | undefined;
}

/** 标准数据验证的单个 `mc:Choice`。 @public */
export interface DataValidationAlternateContentChoice extends DataValidationFormulaBranch {
    /** 原始 `Requires` 属性文本（空白分隔的命名空间前缀列表）。 */
    readonly requires: string;
    /** 按 `Requires` 声明顺序解析出的命名空间 URI 列表。 */
    readonly requiresNamespaces: readonly string[];
}

/** 标准数据验证中按声明顺序保留的兼容性分支。 @public */
export interface DataValidationAlternateContent {
    readonly choices: readonly DataValidationAlternateContentChoice[];
    /** 省略时为 `undefined`，空回退仍保留分支对象。 */
    readonly fallback: DataValidationFormulaBranch | undefined;
}

/**
 * 单条数据验证规则（对应 `<dataValidation>`，ECMA-376 Part 1 §18.3.1.32）。
 * @public
 */
export interface DataValidation extends DataValidationFormulaBranch {
    /** 当前规则的修订标识（xr:uid）。 */
    readonly uid: string | undefined;
    /** 区域列表原文，保留整行、整列简写和绝对标记。 */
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
    /** 兼容性分支独立于直接声明的 list、formula1 和 formula2。 */
    readonly alternateContent: DataValidationAlternateContent | undefined;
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
    ctx: PartParseContext,
    hostNs: string,
): DataValidations {
    const partPath = ctx.path;
    const attrs = readDataValidationsAttributes(tag, partPath);
    const dataValidations: DataValidation[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'dataValidation')) {
            return;
        }
        dataValidations.push(readDataValidation(r, child, partPath, hostNs));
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

function isValidationNamespace(ns: string | undefined): boolean {
    return isSpreadsheetNs(ns) || ns === X12AC_NS;
}

function readDataValidation(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    hostNs: string,
): DataValidation {
    const sqref = readWorksheetSqref(tag, path);
    const attrs = readDataValidationAttributes(tag, path);
    let alternateContent: DataValidationAlternateContent | undefined;
    const direct = readFormulaBranch(r, path, hostNs, (child) => {
        if (alternateContent !== undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Duplicate mc:AlternateContent in dataValidation in ${path}`,
                { path },
            );
        }
        const readBranch = () => readFormulaBranch(r, path, hostNs);
        alternateContent = readAlternatives(
            r,
            child,
            path,
            'INVALID_WORKSHEET',
            isValidationNamespace,
            readBranch,
            readBranch,
        );
    });
    return { sqref, ...attrs, ...direct, alternateContent };
}

// 直接声明、各 Choice 与 Fallback 分别检查顺序和基数。只有直接声明允许兼容性容器。
function readFormulaBranch(
    r: XmlReader,
    path: string,
    hostNs: string,
    readAlternateContent?: (tag: XmlStartTag) => void,
): DataValidationFormulaBranch {
    let list: string | undefined;
    let formula1: string | undefined;
    let formula2: string | undefined;
    function invalid(reason: string): XlsxError {
        return new XlsxError('INVALID_WORKSHEET', `${reason} inside <dataValidation> in ${path}`, {
            path,
        });
    }
    r.readChildren((child) => {
        const { name, namespace } = child;
        const standard = readAlternateContent ? isSpreadsheetNs(namespace) : namespace === hostNs;
        if (namespace === MC_NS && name === 'AlternateContent') {
            if (!readAlternateContent) throw invalid('Nested mc:AlternateContent');
            if (formula2 !== undefined) throw invalid('mc:AlternateContent after <formula2>');
            readAlternateContent(child);
        } else if (namespace === X12AC_NS && name === 'list') {
            if (list !== undefined) throw invalid('Duplicate <x12ac:list>');
            if (formula1 !== undefined || formula2 !== undefined) {
                throw invalid('<x12ac:list> must precede <formula1> and <formula2>');
            }
            list = decodeXstring(r.readText());
        } else if (standard && name === 'formula1') {
            if (formula1 !== undefined) throw invalid('Duplicate <formula1>');
            if (formula2 !== undefined) throw invalid('<formula1> must precede <formula2>');
            formula1 = decodeXstring(r.readText());
        } else if (standard && name === 'formula2') {
            if (formula2 !== undefined) throw invalid('Duplicate <formula2>');
            formula2 = decodeXstring(r.readText());
        } else if (
            !readAlternateContent &&
            (isValidationNamespace(namespace) || namespace === MC_NS)
        ) {
            throw invalid(`Unexpected <${name}> in compatibility branch`);
        }
    });
    return { list, formula1, formula2 };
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
