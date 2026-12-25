import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseSqref } from '../../common/cell-ref.js';
import { XlsxError } from '../../errors.js';

import { decodeXstring } from '../../common/text.js';
import {
    type DataValidation,
    readDataValidationAttributes,
    readDataValidationsAttributes,
} from './data-validations.js';
import { X14, XM, type XmSqref, invalid, readSingleChild, readXmSqref } from './x14-common.js';

const X12AC = 'http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac';

/**
 * 工作表数据验证扩展（[MS-XLSX] §2.6.3）。count 保留文件声明，规则按文档顺序排列。
 * @public
 */
export interface X14DataValidationsExtension {
    readonly type: 'dataValidations';
    readonly uri: string;
    readonly count: number | undefined;
    readonly disablePrompts: boolean | undefined;
    readonly xWindow: number | undefined;
    readonly yWindow: number | undefined;
    readonly dataValidations: readonly X14DataValidation[];
}

/**
 * 扩展数据验证（[MS-XLSX] §2.6.5）。uid 来自 xr:uid，目标可包括多个区域。
 * list 保留 x12ac:list 文本，formula1 和 formula2 分别保留嵌套的 xm:f。
 * 两个公式可独立省略，仅读到 formula2 时仍保留在原字段。
 * @public
 */
export interface X14DataValidation extends Omit<DataValidation, 'sqref' | 'formula1' | 'formula2'> {
    readonly sqref: XmSqref;
    readonly list: string | undefined;
    readonly formula1: { readonly f: string } | undefined;
    readonly formula2: { readonly f: string } | undefined;
}

export function readX14DataValidations(
    r: XmlReader,
    tag: XmlStartTag,
    uri: string,
    path: string,
): X14DataValidationsExtension {
    const attrs = readDataValidationsAttributes(tag, path);
    const dataValidations: X14DataValidation[] = [];
    r.readChildren((rule) => {
        if (rule.namespace !== X14 || rule.name !== 'dataValidation')
            throw invalid(path, 'Expected x14:dataValidation');
        if (dataValidations.length >= 65534)
            throw invalid(path, 'Too many x14:dataValidation rules');
        dataValidations.push(readRule(r, rule, path));
    });
    if (!dataValidations.length) throw invalid(path, 'Empty x14:dataValidations');
    return { type: 'dataValidations', uri, ...attrs, dataValidations };
}

const TEXT_LIMITS = [
    ['errorTitle', 32],
    ['promptTitle', 32],
    ['error', 225],
    ['prompt', 255],
] as const;

function readRule(r: XmlReader, tag: XmlStartTag, path: string): X14DataValidation {
    const attrs = readDataValidationAttributes(tag, path);
    for (const [key, limit] of TEXT_LIMITS) {
        const text = attrs[key];
        if (!text || text.length <= limit) continue;
        // 按 Unicode 码点计数，超过上限即停止。
        let length = 0;
        for (const _ of text) {
            if (++length > limit)
                throw invalid(path, `Too many characters in ${key} on x14:dataValidation`);
        }
    }
    let formula1: X14DataValidation['formula1'];
    let formula2: X14DataValidation['formula2'];
    let list: string | undefined;
    let sqref: XmSqref | undefined;
    r.readChildren((child) => {
        if (sqref) throw invalid(path, 'Unexpected element after xm:sqref');
        if (child.namespace === XM && child.name === 'sqref') {
            sqref = readXmSqref(r, child, path);
            if (!sqref.text.trim()) throw invalid(path, 'Empty xm:sqref on x14:dataValidation');
            if (!parseSqref(sqref.text)) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid xm:sqref ${JSON.stringify(sqref.text)} in ${path}`,
                    { path, cellRef: sqref.text },
                );
            }
        } else if (
            child.namespace === X12AC &&
            child.name === 'list' &&
            list === undefined &&
            !formula1 &&
            !formula2
        ) {
            list = decodeXstring(r.readText());
        } else if (
            child.namespace === X14 &&
            child.name === 'formula1' &&
            !formula1 &&
            !formula2 &&
            list === undefined
        ) {
            formula1 = readFormula(r, path);
        } else if (
            child.namespace === X14 &&
            child.name === 'formula2' &&
            !formula2 &&
            list === undefined
        ) {
            formula2 = readFormula(r, path);
        } else {
            throw invalid(path, `Unexpected or out-of-order <${child.name}> in x14:dataValidation`);
        }
    });
    if (!sqref) throw invalid(path, 'Missing xm:sqref on x14:dataValidation');

    if (list !== undefined && attrs.type !== 'list' && attrs.type !== 'custom')
        throw invalid(path, 'Unexpected x12ac:list on x14:dataValidation');
    return { ...attrs, sqref, formula1, formula2, list };
}

function readFormula(r: XmlReader, path: string) {
    return readSingleChild(r, XM, 'f', path, () => {
        const f = decodeXstring(r.readText());
        if (!f.trim()) throw invalid(path, 'Empty xm:f in x14:dataValidation');
        return { f };
    });
}
