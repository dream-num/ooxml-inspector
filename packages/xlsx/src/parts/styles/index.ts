import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readBorders } from './borders.js';
import type { Border } from './borders.js';
import { readCellStyles } from './cell-styles.js';
import type { CellStyle } from './cell-styles.js';
import { readStyleColors } from './colors.js';
import type { StyleColors } from './colors.js';
import { readDxfs } from './dxfs.js';
import type { Dxf } from './dxfs.js';
import { readStylesExtensions } from './extensions.js';
import type { StylesExtension } from './extensions.js';
import { readFills } from './fills.js';
import type { Fill } from './fills.js';
import { readFonts } from './fonts.js';
import type { Font } from './fonts.js';
import { readNumFmts } from './num-fmts.js';
import type { NumFmt } from './num-fmts.js';
import { readTableStyles } from './table-styles.js';
import type { TableStyles } from './table-styles.js';
import { readXfs } from './xfs.js';
import type { Xf } from './xfs.js';

export type { CellAlignment, HorizontalAlignment, VerticalAlignment } from './alignment.js';
export type { Border, BorderPr, BorderStyle } from './borders.js';
export type { CellStyle } from './cell-styles.js';
export type { StyleColor } from './color.js';
export type { RgbColor, StyleColors } from './colors.js';
export type { Dxf } from './dxfs.js';
export type {
    SlicerStyle,
    SlicerStyleElement,
    SlicerStylesExtension,
    StylesExtension,
    TimelineStyle,
    TimelineStyleElement,
    TimelineStylesExtension,
} from './extensions.js';
export type {
    Fill,
    GradientFill,
    GradientStop,
    GradientType,
    PatternFill,
    PatternType,
} from './fills.js';
export type { Font, FontScheme, RunPr, UnderlineValue, VerticalAlignFont } from './fonts.js';
export type { NumFmt } from './num-fmts.js';
export type { CellProtection } from './protection.js';
export type {
    TableStyle,
    TableStyleElement,
    TableStyles,
    TableStyleType,
} from './table-styles.js';
export type { Xf } from './xfs.js';

/**
 * `xl/styles.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.8.39 `<styleSheet>`）。
 * @public
 */
export interface StylesPart extends XmlPartModel {
    readonly numFmts: readonly NumFmt[];
    readonly fonts: readonly Font[];
    readonly fills: readonly Fill[];
    readonly borders: readonly Border[];
    readonly cellStyleXfs: readonly Xf[];
    readonly cellXfs: readonly Xf[];
    readonly cellStyles: readonly CellStyle[];
    readonly dxfs: readonly Dxf[];
    readonly tableStyles: TableStyles | undefined;
    readonly colors: StyleColors | undefined;
    readonly extLst: readonly StylesExtension[];
}

/**
 * 通过 `XmlReader` 单遍流式解析样式表 Part 为忠实的 `StylesPart`。
 */
export function parseStylesPart(part: Part): StylesPart {
    const bytes = part.bytes();
    const partPath = part.path;

    let numFmts: readonly NumFmt[] | undefined;
    let fonts: readonly Font[] | undefined;
    let fills: readonly Fill[] | undefined;
    let borders: readonly Border[] | undefined;
    let cellStyleXfs: readonly Xf[] | undefined;
    let cellXfs: readonly Xf[] | undefined;
    let cellStyles: readonly CellStyle[] | undefined;
    let dxfs: readonly Dxf[] | undefined;
    let tableStyles: TableStyles | undefined;
    let colors: StyleColors | undefined;
    let extLst: readonly StylesExtension[] | undefined;

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'styleSheet')) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Expected root element <styleSheet> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) {
                return;
            }
            switch (child.name) {
                case 'numFmts':
                    if (numFmts !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <numFmts> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    numFmts = readNumFmts(r, partPath);
                    break;
                case 'fonts':
                    if (fonts !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <fonts> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    fonts = readFonts(r, partPath);
                    break;
                case 'fills':
                    if (fills !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <fills> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    fills = readFills(r, partPath);
                    break;
                case 'borders':
                    if (borders !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <borders> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    borders = readBorders(r, partPath);
                    break;
                case 'cellStyleXfs':
                    if (cellStyleXfs !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <cellStyleXfs> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    cellStyleXfs = readXfs(r, partPath);
                    break;
                case 'cellXfs':
                    if (cellXfs !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <cellXfs> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    cellXfs = readXfs(r, partPath);
                    break;
                case 'cellStyles':
                    if (cellStyles !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <cellStyles> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    cellStyles = readCellStyles(r, partPath);
                    break;
                case 'dxfs':
                    if (dxfs !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <dxfs> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    dxfs = readDxfs(r, partPath);
                    break;
                case 'tableStyles':
                    if (tableStyles !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <tableStyles> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    validateOptionalCount(child, partPath);
                    tableStyles = readTableStyles(r, child, partPath);
                    break;
                case 'colors':
                    if (colors !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <colors> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    colors = readStyleColors(r, partPath);
                    break;
                case 'extLst':
                    if (extLst !== undefined) {
                        throw new XlsxError(
                            'INVALID_STYLES',
                            `Duplicate <extLst> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    extLst = readStylesExtensions(r, partPath);
                    break;
            }
        });
    });

    return {
        path: partPath,
        rawPart: part,
        xmlDocument: createLazyXmlDocument(bytes),
        numFmts: numFmts ?? [],
        fonts: fonts ?? [],
        fills: fills ?? [],
        borders: borders ?? [],
        cellStyleXfs: cellStyleXfs ?? [],
        cellXfs: cellXfs ?? [],
        cellStyles: cellStyles ?? [],
        dxfs: dxfs ?? [],
        tableStyles,
        colors,
        extLst: extLst ?? [],
    };
}

function validateOptionalCount(tag: XmlStartTag, partPath: string): void {
    const rawCount = tag.attr('count');
    if (rawCount !== undefined && parseUnsignedInt(rawCount) === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid count ${JSON.stringify(rawCount)} on <${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
}
