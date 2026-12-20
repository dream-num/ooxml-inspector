import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readWithExtLst } from '../shared/ext-lst.js';
import { readCellAlignment } from './alignment.js';
import type { CellAlignment } from './alignment.js';
import { type XfExtension, complementReader } from './complements.js';
import { readCellProtection } from './protection.js';
import type { CellProtection } from './protection.js';

/**
 * 单元格/命名样式格式记录（对应 `<xf>`，ECMA-376 Part 1 §18.8.45）。
 * @public
 */
export interface Xf {
    readonly numFmtId: number | undefined;
    readonly fontId: number | undefined;
    readonly fillId: number | undefined;
    readonly borderId: number | undefined;
    readonly xfId: number | undefined;
    readonly quotePrefix: boolean | undefined;
    readonly pivotButton: boolean | undefined;
    readonly applyNumberFormat: boolean | undefined;
    readonly applyFont: boolean | undefined;
    readonly applyFill: boolean | undefined;
    readonly applyBorder: boolean | undefined;
    readonly applyAlignment: boolean | undefined;
    readonly applyProtection: boolean | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly protection: CellProtection | undefined;
    readonly extLst: readonly XfExtension[];
}

/**
 * 流式读取 `<cellStyleXfs>` 或 `<cellXfs>` 容器节点下的全部 `<xf>` 子元素。
 */
export function readXfs(
    r: XmlReader,
    partPath: string,
    parent: 'cellXfs' | 'cellStyleXfs',
): readonly Xf[] {
    const xfs: Xf[] = [];
    const parseKnown =
        parent === 'cellXfs' ? complementReader('xfComplement', partPath) : undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'xf')) {
            return;
        }
        xfs.push(readXf(r, child, partPath, parseKnown));
    });
    return xfs;
}

function readXf(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    parseKnown: ReturnType<typeof complementReader<'xfComplement'>> | undefined,
): Xf {
    const numFmtId = parseOptionalUint(tag.attr('numFmtId'), 'numFmtId', partPath);
    const fontId = parseOptionalUint(tag.attr('fontId'), 'fontId', partPath);
    const fillId = parseOptionalUint(tag.attr('fillId'), 'fillId', partPath);
    const borderId = parseOptionalUint(tag.attr('borderId'), 'borderId', partPath);
    const xfId = parseOptionalUint(tag.attr('xfId'), 'xfId', partPath);

    const quotePrefix = parseOptionalBool(tag.attr('quotePrefix'), 'quotePrefix', partPath);
    const pivotButton = parseOptionalBool(tag.attr('pivotButton'), 'pivotButton', partPath);
    const applyNumberFormat = parseOptionalBool(
        tag.attr('applyNumberFormat'),
        'applyNumberFormat',
        partPath,
    );
    const applyFont = parseOptionalBool(tag.attr('applyFont'), 'applyFont', partPath);
    const applyFill = parseOptionalBool(tag.attr('applyFill'), 'applyFill', partPath);
    const applyBorder = parseOptionalBool(tag.attr('applyBorder'), 'applyBorder', partPath);
    const applyAlignment = parseOptionalBool(
        tag.attr('applyAlignment'),
        'applyAlignment',
        partPath,
    );
    const applyProtection = parseOptionalBool(
        tag.attr('applyProtection'),
        'applyProtection',
        partPath,
    );

    let alignment: CellAlignment | undefined;
    let protection: CellProtection | undefined;

    const extLst = readWithExtLst(
        r,
        partPath,
        'INVALID_STYLES',
        tag,
        (child) => {
            switch (child.name) {
                case 'alignment':
                    if (alignment !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <alignment> inside <xf> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    if (protection !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Invalid element order: <alignment> must precede <protection> inside <xf> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    alignment = readCellAlignment(child, partPath);
                    break;
                case 'protection':
                    if (protection !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <protection> inside <xf> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    protection = readCellProtection(child, partPath);
                    break;
            }
        },
        parseKnown,
    );

    return {
        numFmtId,
        fontId,
        fillId,
        borderId,
        xfId,
        quotePrefix,
        pivotButton,
        applyNumberFormat,
        applyFont,
        applyFill,
        applyBorder,
        applyAlignment,
        applyProtection,
        alignment,
        protection,
        extLst,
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
            'INVALID_STYLES',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <xf> in ${partPath}`,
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
            'INVALID_STYLES',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <xf> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
