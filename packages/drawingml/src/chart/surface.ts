import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { DrawingMlError } from '../errors.js';
import { readDrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import {
    readChartBoolean,
    readChartDouble,
    readChartEnum,
    readChartUnsignedInt,
} from './values.js';

/**
 * 系列、数据点、底面或墙面的图片选项（ECMA-376 Part 1 §21.2.2.138）。
 * @public
 */
export interface ChartPictureOptions {
    readonly applyToFront: boolean | undefined;
    readonly applyToSides: boolean | undefined;
    readonly applyToEnd: boolean | undefined;
    readonly pictureFormat: 'stretch' | 'stack' | 'stackScale' | undefined;
    readonly pictureStackUnit: number | undefined;
}

/**
 * 图表底面或墙面（CT_Surface，§21.2.2.11、§21.2.2.69、§21.2.2.191）。
 * @public
 */
export interface ChartSurface {
    /** 整百分点。裸整数为 number，带百分号时保留原字符串。 */
    readonly thickness: number | string | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly pictureOptions: ChartPictureOptions | undefined;
    readonly extLst: readonly DrawingExtension[];
}

const FORMATS = new Set(['stretch', 'stack', 'stackScale']);
const PICTURE_ORDER = [
    'applyToFront',
    'applyToSides',
    'applyToEnd',
    'pictureFormat',
    'pictureStackUnit',
];
const SURFACE_ORDER = ['thickness', 'spPr', 'pictureOptions', 'extLst'];

function orderedChildren(
    r: XmlReader,
    cNs: string,
    partPath: string,
    parent: string,
    order: readonly string[],
    read: (child: XmlStartTag) => void,
) {
    let last = -1;
    r.readChildren((child) => {
        if (child.namespace !== cNs) return;
        const i = order.indexOf(child.name);
        if (i <= last)
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected or out-of-order <c:${child.name}> in <c:${parent}> in ${partPath}`,
                { path: partPath },
            );
        last = i;
        read(child);
    });
}

function checkLeaf(r: XmlReader, cNs: string, partPath: string, parent: string) {
    r.readChildren((child) => {
        if (child.namespace === cNs)
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected <c:${child.name}> in <c:${parent}> in ${partPath}`,
                { path: partPath },
            );
    });
}

export function readChartPictureOptions(
    r: XmlReader,
    cNs: string,
    partPath: string,
): ChartPictureOptions {
    let applyToFront: boolean | undefined;
    let applyToSides: boolean | undefined;
    let applyToEnd: boolean | undefined;
    let pictureFormat: ChartPictureOptions['pictureFormat'];
    let pictureStackUnit: number | undefined;
    orderedChildren(r, cNs, partPath, 'pictureOptions', PICTURE_ORDER, (child) => {
        const context = `<c:${child.name}>`;
        switch (child.name) {
            case 'applyToFront':
                applyToFront = readChartBoolean(child, context, partPath);
                break;
            case 'applyToSides':
                applyToSides = readChartBoolean(child, context, partPath);
                break;
            case 'applyToEnd':
                applyToEnd = readChartBoolean(child, context, partPath);
                break;
            case 'pictureFormat':
                pictureFormat = readChartEnum<NonNullable<ChartPictureOptions['pictureFormat']>>(
                    child,
                    FORMATS,
                    context,
                    partPath,
                );
                break;
            case 'pictureStackUnit':
                // [MS-OI29500] §2.1.1517 仅允许 stackScale 携带单位，反向不要求单位存在。
                if (pictureFormat !== 'stackScale')
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `<c:pictureStackUnit> requires stackScale in ${partPath}`,
                        { path: partPath },
                    );
                pictureStackUnit = readChartDouble(child, context, partPath, { minExclusive: 0 });
                break;
        }
        checkLeaf(r, cNs, partPath, child.name);
    });
    return { applyToFront, applyToSides, applyToEnd, pictureFormat, pictureStackUnit };
}

export function readChartSurface(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    isStrict: boolean,
    partPath: string,
    parent: string,
): ChartSurface {
    let thickness: ChartSurface['thickness'];
    let spPr: DrawingShapeProperties | undefined;
    let pictureOptions: ChartPictureOptions | undefined;
    let extLst: readonly DrawingExtension[] = [];
    orderedChildren(r, cNs, partPath, parent, SURFACE_ORDER, (child) => {
        switch (child.name) {
            case 'thickness': {
                const raw = child.attr('val');
                if (raw !== undefined && /^[0-9]+%$/.test(raw)) thickness = raw;
                else if (!isStrict)
                    thickness = readChartUnsignedInt(child, '<c:thickness>', partPath);
                else
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Expected percentage on <c:thickness> in ${partPath}`,
                        { path: partPath },
                    );
                checkLeaf(r, cNs, partPath, child.name);
                return;
            }
            case 'spPr':
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'pictureOptions':
                pictureOptions = readChartPictureOptions(r, cNs, partPath);
                return;
            case 'extLst':
                extLst = readDrawingExtLst(r, cNs, false, 'INVALID_CHART', partPath);
                return;
        }
    });
    return { thickness, spPr, pictureOptions, extLst };
}
