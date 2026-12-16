import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseSqref } from '../../common/cell-ref.js';
import { isSpreadsheetTag } from '../../common/namespace.js';
import { parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 单条工作表忽略错误规则（对应 `<ignoredError>`，ECMA-376 Part 1 §18.3.1.51）。
 * @public
 */
export interface IgnoredError {
    readonly sqref: string;
    readonly evalError: boolean | undefined;
    readonly twoDigitTextYear: boolean | undefined;
    readonly numberStoredAsText: boolean | undefined;
    readonly formula: boolean | undefined;
    readonly formulaRange: boolean | undefined;
    readonly unlockedFormula: boolean | undefined;
    readonly emptyCellReference: boolean | undefined;
    readonly listDataValidation: boolean | undefined;
    readonly calculatedColumn: boolean | undefined;
}

/**
 * 流式读取 `<ignoredErrors>` 容器节点。
 */
export function readIgnoredErrors(r: XmlReader, partPath: string): readonly IgnoredError[] {
    const out: IgnoredError[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'ignoredError')) {
            return;
        }
        out.push(readIgnoredError(child, partPath));
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<ignoredErrors> requires at least one <ignoredError> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readIgnoredError(tag: XmlStartTag, partPath: string): IgnoredError {
    const sqref = tag.attr('sqref');
    if (sqref === undefined || sqref.trim().length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing or empty sqref on <ignoredError> in ${partPath}`,
            { path: partPath },
        );
    }
    if (parseSqref(sqref) === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid sqref ${JSON.stringify(sqref)} on <ignoredError> in ${partPath}`,
            { path: partPath, cellRef: sqref },
        );
    }

    return {
        sqref,
        evalError: parseOptionalBool(tag.attr('evalError'), 'evalError', partPath),
        twoDigitTextYear: parseOptionalBool(
            tag.attr('twoDigitTextYear'),
            'twoDigitTextYear',
            partPath,
        ),
        numberStoredAsText: parseOptionalBool(
            tag.attr('numberStoredAsText'),
            'numberStoredAsText',
            partPath,
        ),
        formula: parseOptionalBool(tag.attr('formula'), 'formula', partPath),
        formulaRange: parseOptionalBool(tag.attr('formulaRange'), 'formulaRange', partPath),
        unlockedFormula: parseOptionalBool(
            tag.attr('unlockedFormula'),
            'unlockedFormula',
            partPath,
        ),
        emptyCellReference: parseOptionalBool(
            tag.attr('emptyCellReference'),
            'emptyCellReference',
            partPath,
        ),
        listDataValidation: parseOptionalBool(
            tag.attr('listDataValidation'),
            'listDataValidation',
            partPath,
        ),
        calculatedColumn: parseOptionalBool(
            tag.attr('calculatedColumn'),
            'calculatedColumn',
            partPath,
        ),
    };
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
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <ignoredError> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
