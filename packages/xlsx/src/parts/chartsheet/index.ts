import type { Part } from '@ooxml-inspector/opc';
import { XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_STRICT_NS,
    isSpreadsheetNs,
} from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { XlsxError } from '../../errors.js';
import { readCustomViews, readViewChildren, viewAttributes } from '../shared/custom-views.js';
import { type DrawingHF, readDrawingHF } from '../shared/drawing-hf.js';
import { readExtLst, readWithExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readStyleColor } from '../styles/color.js';
import type { StyleColor } from '../styles/color.js';
import type { SheetState } from '../workbook/index.js';
import { readHeaderFooter } from '../worksheet/header-footer.js';
import type { HeaderFooter } from '../worksheet/header-footer.js';
import type { WorksheetRelRef } from '../worksheet/index.js';
import { readPageMargins } from '../worksheet/page-setup.js';
import type { PageMargins, PageOrientation } from '../worksheet/page-setup.js';

/**
 * 图表工作表属性（`<sheetPr>`，ECMA-376 Part 1 §18.3.1.82 `CT_ChartsheetPr`）。
 * @public
 */
export interface ChartsheetPr {
    readonly published: boolean | undefined;
    readonly codeName: string | undefined;
    readonly tabColor: StyleColor | undefined;
}

/**
 * 图表工作表视图（`<sheetView>`，ECMA-376 Part 1 §18.3.1.87 `CT_ChartsheetView`）。
 * @public
 */
export interface ChartsheetView {
    readonly tabSelected: boolean | undefined;
    readonly zoomScale: number | undefined;
    readonly workbookViewId: number;
    readonly zoomToFit: boolean | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 图表工作表保护（`<sheetProtection>`，ECMA-376 Part 1 §18.3.1.85 `CT_ChartsheetProtection`）。
 * @public
 */
export interface ChartsheetProtection {
    readonly password: string | undefined;
    readonly algorithmName: string | undefined;
    readonly hashValue: string | undefined;
    readonly saltValue: string | undefined;
    readonly spinCount: number | undefined;
    readonly content: boolean | undefined;
    readonly objects: boolean | undefined;
}

/**
 * 图表工作表页面设置（`<pageSetup>`，ECMA-376 Part 1 §18.3.1.63 `CT_CsPageSetup`）。
 * @public
 */
export interface ChartsheetPageSetup {
    readonly paperSize: number | undefined;
    readonly paperHeight: string | undefined;
    readonly paperWidth: string | undefined;
    readonly firstPageNumber: number | undefined;
    readonly orientation: PageOrientation | undefined;
    readonly usePrinterDefaults: boolean | undefined;
    readonly blackAndWhite: boolean | undefined;
    readonly draft: boolean | undefined;
    readonly useFirstPageNumber: boolean | undefined;
    readonly horizontalDpi: number | undefined;
    readonly verticalDpi: number | undefined;
    readonly copies: number | undefined;
    readonly rId: string | undefined;
}

/**
 * 图表工作表自定义视图（ECMA-376 Part 1 §18.3.1.24）。
 * @public
 */
export interface CustomChartsheetView {
    readonly guid: string;
    readonly scale: number | undefined;
    readonly state: SheetState | undefined;
    readonly zoomToFit: boolean | undefined;
    readonly pageMargins: PageMargins | undefined;
    readonly pageSetup: ChartsheetPageSetup | undefined;
    readonly headerFooter: HeaderFooter | undefined;
}

/**
 * 图表工作表 Part（`xl/chartsheets/sheet*.xml`，ECMA-376 Part 1 §18.3.1.12 `CT_Chartsheet`）的 1:1 忠实只读模型。
 * @public
 */
export interface ChartsheetPart extends XmlPartModel {
    readonly sheetPr: ChartsheetPr | undefined;
    readonly sheetViews: readonly ChartsheetView[];
    readonly sheetProtection: ChartsheetProtection | undefined;
    readonly customSheetViews: readonly CustomChartsheetView[] | undefined;
    readonly pageMargins: PageMargins | undefined;
    readonly pageSetup: ChartsheetPageSetup | undefined;
    readonly headerFooter: HeaderFooter | undefined;
    readonly drawing: WorksheetRelRef;
    readonly legacyDrawing: WorksheetRelRef | undefined;
    readonly legacyDrawingHF: WorksheetRelRef | undefined;
    readonly drawingHF: DrawingHF | undefined;
    readonly picture: WorksheetRelRef | undefined;
    readonly extLst: readonly UnknownExtension[];
}

const CHARTSHEET_CHILD_ORDER = new Map<string, number>([
    ['sheetPr', 0],
    ['sheetViews', 1],
    ['sheetProtection', 2],
    ['customSheetViews', 3],
    ['pageMargins', 4],
    ['pageSetup', 5],
    ['headerFooter', 6],
    ['drawing', 7],
    ['legacyDrawing', 8],
    ['legacyDrawingHF', 9],
    ['drawingHF', 10],
    ['picture', 11],
    ['webPublishItems', 12],
    ['extLst', 13],
]);

const PAGE_ORIENTATIONS = new Set<string>(['default', 'portrait', 'landscape']);
const POSITIVE_UNIVERSAL_MEASURE_PATTERN = /^[0-9]+(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)$/;
const HEX_SHORT_PATTERN = /^[0-9A-Fa-f]{4}$/;
const BASE64_PATTERN =
    /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/][AQgw]==|[A-Za-z0-9+/]{2}[AEIMQUYcgkosw048]=)?$/;
const XML_UINT_PATTERN = /^\+?\d+$/;
const MAX_UINT = 0xffffffff;

/**
 * 流式解析 `xl/chartsheets/sheet*.xml` 为忠实的 {@link ChartsheetPart}。
 */
export function parseChartsheetPart(part: Part): ChartsheetPart {
    const bytes = part.bytes();
    const partPath = part.path;

    let sheetPr: ChartsheetPr | undefined;
    let sheetViews: readonly ChartsheetView[] | undefined;
    let sheetProtection: ChartsheetProtection | undefined;
    let customSheetViews: readonly CustomChartsheetView[] | undefined;
    let pageMargins: PageMargins | undefined;
    let pageSetup: ChartsheetPageSetup | undefined;
    let headerFooter: HeaderFooter | undefined;
    let drawing: WorksheetRelRef | undefined;
    let legacyDrawing: WorksheetRelRef | undefined;
    let legacyDrawingHF: WorksheetRelRef | undefined;
    let drawingHF: DrawingHF | undefined;
    let picture: WorksheetRelRef | undefined;
    let extLst: readonly UnknownExtension[] = [];

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (
                root.name !== 'chartsheet' ||
                root.namespace === undefined ||
                !isSpreadsheetNs(root.namespace)
            ) {
                throw new XlsxError(
                    'INVALID_CHARTSHEET',
                    `Expected root element <chartsheet> in SpreadsheetML namespace in ${partPath}`,
                    { path: partPath },
                );
            }
            const rootNs = root.namespace;
            const isStrict = rootNs === SPREADSHEET_STRICT_NS;
            const relNs = isStrict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
            let lastOrder = -1;

            r.readChildren((child) => {
                if (child.namespace !== rootNs) {
                    if (child.name === 'drawingHF' && isSpreadsheetNs(child.namespace))
                        throw new XlsxError(
                            'INVALID_CHARTSHEET',
                            `Invalid <drawingHF> namespace in ${partPath}`,
                            { path: partPath },
                        );
                    return;
                }
                const order = CHARTSHEET_CHILD_ORDER.get(child.name);
                if (order === undefined) {
                    throw new XlsxError(
                        'INVALID_CHARTSHEET',
                        `Unexpected element <${child.name}> in <chartsheet> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (order === lastOrder) {
                    throw new XlsxError(
                        'INVALID_CHARTSHEET',
                        `Duplicate <${child.name}> element in <chartsheet> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (order < lastOrder) {
                    throw new XlsxError(
                        'INVALID_CHARTSHEET',
                        `Invalid element order for <${child.name}> in <chartsheet> in ${partPath}`,
                        { path: partPath },
                    );
                }
                lastOrder = order;

                switch (child.name) {
                    case 'sheetPr':
                        sheetPr = readChartsheetPr(r, child, rootNs, partPath);
                        return;
                    case 'sheetViews':
                        sheetViews = readChartsheetViews(r, rootNs, partPath);
                        return;
                    case 'sheetProtection':
                        sheetProtection = readChartsheetProtection(child, isStrict, partPath);
                        return;
                    case 'customSheetViews':
                        customSheetViews = readCustomViews(
                            r,
                            child,
                            partPath,
                            'chartsheet',
                            (view) => readCustomChartsheetView(r, view, relNs, partPath),
                        );
                        return;
                    case 'pageMargins':
                        pageMargins = readPageMargins(child, partPath);
                        return;
                    case 'pageSetup':
                        pageSetup = readChartsheetPageSetup(child, relNs, partPath);
                        return;
                    case 'headerFooter':
                        headerFooter = readHeaderFooter(r, child, partPath);
                        return;
                    case 'drawing':
                        drawing = readRelRef(child, relNs, '<drawing>', partPath);
                        return;
                    case 'legacyDrawing':
                        if (isStrict) {
                            throw new XlsxError(
                                'INVALID_CHARTSHEET',
                                `<legacyDrawing> is not allowed in Strict <chartsheet> in ${partPath}`,
                                { path: partPath },
                            );
                        }
                        legacyDrawing = readRelRef(child, relNs, '<legacyDrawing>', partPath);
                        return;
                    case 'legacyDrawingHF':
                        if (isStrict) {
                            throw new XlsxError(
                                'INVALID_CHARTSHEET',
                                `<legacyDrawingHF> is not allowed in Strict <chartsheet> in ${partPath}`,
                                { path: partPath },
                            );
                        }
                        legacyDrawingHF = readRelRef(child, relNs, '<legacyDrawingHF>', partPath);
                        return;
                    case 'picture':
                        picture = readRelRef(child, relNs, '<picture>', partPath);
                        return;
                    case 'drawingHF':
                        drawingHF = readDrawingHF(r, child, partPath, 'INVALID_CHARTSHEET');
                        return;
                    case 'webPublishItems':
                        return;
                    case 'extLst':
                        extLst = readExtLst(
                            r,
                            (ns) => ns === rootNs,
                            'INVALID_CHARTSHEET',
                            partPath,
                        );
                        return;
                }
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new XlsxError('INVALID_CHARTSHEET', `Invalid chartsheet XML: ${err.message}`, {
                path: partPath,
                cause: err,
            });
        }
        if (err instanceof XlsxError && err.code !== 'INVALID_CHARTSHEET') {
            throw new XlsxError('INVALID_CHARTSHEET', err.message, {
                path: err.path ?? partPath,
                cause: err,
            });
        }
        throw err;
    }

    if (sheetViews === undefined) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Missing required <sheetViews> element in <chartsheet> in ${partPath}`,
            { path: partPath },
        );
    }
    if (drawing === undefined) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Missing required <drawing> element in <chartsheet> in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        ...createXmlPartBase(part, bytes),
        sheetPr,
        sheetViews,
        sheetProtection,
        customSheetViews,
        pageMargins,
        pageSetup,
        headerFooter,
        drawing,
        legacyDrawing,
        legacyDrawingHF,
        drawingHF,
        picture,
        extLst,
    };
}

function readChartsheetPr(
    r: XmlReader,
    tag: XmlStartTag,
    rootNs: string,
    partPath: string,
): ChartsheetPr {
    const published = parseOptionalBool(tag.attr('published'), '<sheetPr published>', partPath);
    const codeName = tag.attr('codeName');
    let tabColor: StyleColor | undefined;

    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name !== 'tabColor' || tabColor !== undefined) {
            throw new XlsxError(
                'INVALID_CHARTSHEET',
                `Unexpected or duplicate <${child.name}> in <sheetPr> in ${partPath}`,
                { path: partPath },
            );
        }
        tabColor = readStyleColor(child, partPath, 'INVALID_CHARTSHEET');
    });

    return { published, codeName, tabColor };
}

function readChartsheetViews(
    r: XmlReader,
    rootNs: string,
    partPath: string,
): readonly ChartsheetView[] {
    const out: ChartsheetView[] = [];
    let sawExtLst = false;

    r.readChildren((child) => {
        if (child.namespace !== rootNs) {
            return;
        }
        if (child.name === 'sheetView') {
            if (sawExtLst) {
                throw new XlsxError(
                    'INVALID_CHARTSHEET',
                    `<sheetView> cannot appear after <extLst> in <sheetViews> in ${partPath}`,
                    { path: partPath },
                );
            }
            const rawWbViewId = child.attr('workbookViewId');
            if (rawWbViewId === undefined) {
                throw new XlsxError(
                    'INVALID_CHARTSHEET',
                    `Missing required workbookViewId on <sheetView> in ${partPath}`,
                    { path: partPath },
                );
            }
            const workbookViewId = parseRequiredUint(
                rawWbViewId,
                '<sheetView workbookViewId>',
                partPath,
            );
            const tabSelected = parseOptionalBool(
                child.attr('tabSelected'),
                '<sheetView tabSelected>',
                partPath,
            );
            const zoomScale = parseOptionalUint(
                child.attr('zoomScale'),
                '<sheetView zoomScale>',
                partPath,
            );
            const zoomToFit = parseOptionalBool(
                child.attr('zoomToFit'),
                '<sheetView zoomToFit>',
                partPath,
            );
            const extLst = readWithExtLst(r, partPath, 'INVALID_CHARTSHEET', child);
            out.push({ tabSelected, zoomScale, workbookViewId, zoomToFit, extLst });
            return;
        }
        if (child.name === 'extLst' && !sawExtLst) {
            sawExtLst = true;
            return;
        }
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Unexpected element <${child.name}> in <sheetViews> in ${partPath}`,
            { path: partPath },
        );
    });

    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `<sheetViews> requires at least one <sheetView> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readChartsheetProtection(
    tag: XmlStartTag,
    isStrict: boolean,
    partPath: string,
): ChartsheetProtection {
    const rawPassword = tag.attr('password');
    let password: string | undefined;
    if (rawPassword !== undefined) {
        if (isStrict) {
            throw new XlsxError(
                'INVALID_CHARTSHEET',
                `Legacy password attribute is not allowed on Strict <sheetProtection> in ${partPath}`,
                { path: partPath },
            );
        }
        const trimmed = trimXmlWs(rawPassword);
        if (!HEX_SHORT_PATTERN.test(trimmed)) {
            throw new XlsxError(
                'INVALID_CHARTSHEET',
                `Invalid password ${JSON.stringify(rawPassword)} on <sheetProtection> in ${partPath}`,
                { path: partPath },
            );
        }
        password = trimmed;
    }

    const rawAlg = tag.attr('algorithmName');
    const algorithmName = rawAlg !== undefined ? decodeXstring(rawAlg) : undefined;
    const hashValue = parseOptionalBase64(tag.attr('hashValue'), 'hashValue', partPath);
    const saltValue = parseOptionalBase64(tag.attr('saltValue'), 'saltValue', partPath);
    const spinCount = parseOptionalUint(
        tag.attr('spinCount'),
        '<sheetProtection spinCount>',
        partPath,
    );
    const content = parseOptionalBool(tag.attr('content'), '<sheetProtection content>', partPath);
    const objects = parseOptionalBool(tag.attr('objects'), '<sheetProtection objects>', partPath);

    return {
        password,
        algorithmName,
        hashValue,
        saltValue,
        spinCount,
        content,
        objects,
    };
}

function readCustomChartsheetView(
    r: XmlReader,
    tag: XmlStartTag,
    relNs: string,
    path: string,
): CustomChartsheetView {
    const a = viewAttributes(tag, path, 'chartsheet');
    let pageMargins: PageMargins | undefined;
    let pageSetup: ChartsheetPageSetup | undefined;
    let headerFooter: HeaderFooter | undefined;
    readViewChildren(
        r,
        tag,
        path,
        'chartsheet',
        ['pageMargins', 'pageSetup', 'headerFooter'],
        (child) => {
            switch (child.name) {
                case 'pageMargins':
                    pageMargins = readPageMargins(child, path);
                    break;
                case 'pageSetup':
                    pageSetup = readChartsheetPageSetup(child, relNs, path);
                    break;
                case 'headerFooter':
                    headerFooter = readHeaderFooter(r, child, path);
                    break;
            }
        },
    );
    return {
        guid: a.guid,
        scale: a.uint('scale'),
        state: a.state(),
        zoomToFit: a.flag('zoomToFit'),
        pageMargins,
        pageSetup,
        headerFooter,
    };
}

function readChartsheetPageSetup(
    tag: XmlStartTag,
    relNs: string,
    partPath: string,
): ChartsheetPageSetup {
    const paperHeight = parseOptionalMeasure(tag.attr('paperHeight'), 'paperHeight', partPath);
    const paperWidth = parseOptionalMeasure(tag.attr('paperWidth'), 'paperWidth', partPath);

    const rawOrientation = tag.attr('orientation');
    let orientation: PageOrientation | undefined;
    if (rawOrientation !== undefined) {
        if (!PAGE_ORIENTATIONS.has(rawOrientation)) {
            throw new XlsxError(
                'INVALID_CHARTSHEET',
                `Invalid orientation ${JSON.stringify(rawOrientation)} on <pageSetup> in ${partPath}`,
                { path: partPath },
            );
        }
        orientation = rawOrientation as PageOrientation;
    }

    const rawRId = tag.attr('id', relNs);
    if (rawRId !== undefined && trimXmlWs(rawRId).length === 0) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Empty r:id attribute on <pageSetup> in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        paperSize: parseOptionalUint(tag.attr('paperSize'), '<pageSetup paperSize>', partPath),
        paperHeight,
        paperWidth,
        firstPageNumber: parseOptionalUint(
            tag.attr('firstPageNumber'),
            '<pageSetup firstPageNumber>',
            partPath,
        ),
        orientation,
        usePrinterDefaults: parseOptionalBool(
            tag.attr('usePrinterDefaults'),
            '<pageSetup usePrinterDefaults>',
            partPath,
        ),
        blackAndWhite: parseOptionalBool(
            tag.attr('blackAndWhite'),
            '<pageSetup blackAndWhite>',
            partPath,
        ),
        draft: parseOptionalBool(tag.attr('draft'), '<pageSetup draft>', partPath),
        useFirstPageNumber: parseOptionalBool(
            tag.attr('useFirstPageNumber'),
            '<pageSetup useFirstPageNumber>',
            partPath,
        ),
        horizontalDpi: parseOptionalUint(
            tag.attr('horizontalDpi'),
            '<pageSetup horizontalDpi>',
            partPath,
        ),
        verticalDpi: parseOptionalUint(
            tag.attr('verticalDpi'),
            '<pageSetup verticalDpi>',
            partPath,
        ),
        copies: parseOptionalUint(tag.attr('copies'), '<pageSetup copies>', partPath),
        rId: rawRId,
    };
}

function readRelRef(
    tag: XmlStartTag,
    relNs: string,
    context: string,
    partPath: string,
): WorksheetRelRef {
    const rId = tag.attr('id', relNs);
    if (rId === undefined || trimXmlWs(rId).length === 0) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Missing required r:id attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return { rId };
}

function trimXmlWs(raw: string): string {
    return raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

function parseRequiredUint(raw: string, context: string, partPath: string): number {
    const parsed = parseOptionalUint(raw, context, partPath);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Invalid unsigned integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalUint(
    raw: string | undefined,
    context: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const trimmed = trimXmlWs(raw);
    if (!XML_UINT_PATTERN.test(trimmed)) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Invalid unsigned integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < 0 || n > MAX_UINT) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Unsigned integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

function parseOptionalBool(
    raw: string | undefined,
    context: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const trimmed = trimXmlWs(raw);
    if (trimmed === '1' || trimmed === 'true') {
        return true;
    }
    if (trimmed === '0' || trimmed === 'false') {
        return false;
    }
    throw new XlsxError(
        'INVALID_CHARTSHEET',
        `Invalid boolean ${JSON.stringify(raw)} on ${context} in ${partPath}`,
        { path: partPath },
    );
}

function parseOptionalBase64(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): string | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const compact = raw.replace(/[ \t\r\n]+/g, '');
    if (!BASE64_PATTERN.test(compact)) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Invalid base64 ${attrName} ${JSON.stringify(raw)} on <sheetProtection> in ${partPath}`,
            { path: partPath },
        );
    }
    return compact;
}

function parseOptionalMeasure(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): string | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (!POSITIVE_UNIVERSAL_MEASURE_PATTERN.test(raw)) {
        throw new XlsxError(
            'INVALID_CHARTSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <pageSetup> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw;
}
