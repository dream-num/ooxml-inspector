import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseChartDoubleValue } from '../chart/values.js';
import type { ChartNumFmt } from '../chart/values.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingTextBody } from '../main/text-body.js';
import { readText } from './data.js';
import type { ChartExText } from './data.js';
import {
    readNumberFormat,
    readOffset,
    readShapeProperties,
    readTextProperties,
    rejectCxChildren,
} from './formatting.js';
import type { ChartExReader } from './reader.js';

/** ChartEx 坐标轴声明与缩放参数。 @public */
export type ChartExAxis = {
    readonly id: number;
    readonly hidden: boolean | undefined;
    readonly title: ChartExAxisTitle | undefined;
    readonly units: ChartExAxisUnits | undefined;
    readonly majorGridlines: ChartExGridlines | undefined;
    readonly minorGridlines: ChartExGridlines | undefined;
    readonly majorTickMarks: ChartExTickMarks | undefined;
    readonly minorTickMarks: ChartExTickMarks | undefined;
    readonly tickLabels: { readonly extLst: readonly DrawingExtension[] } | undefined;
    readonly numFmt: ChartNumFmt | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
    readonly extLst: readonly DrawingExtension[];
} & ChartExScaling;

/** ChartEx 分类轴或数值轴的缩放声明。 @public */
export type ChartExScaling =
    | { readonly catScaling: { readonly gapWidth: number | 'auto' | undefined } }
    | {
          readonly valScaling: {
              readonly min: number | 'auto' | undefined;
              readonly max: number | 'auto' | undefined;
              readonly majorUnit: number | 'auto' | undefined;
              readonly minorUnit: number | 'auto' | undefined;
          };
      };

/** 坐标轴标题与显示单位标签共用的文本和格式声明。 @public */
export interface ChartExAxisText {
    readonly tx: ChartExText | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** 坐标轴标题，偏移量单位为英寸。 @public */
export interface ChartExAxisTitle extends ChartExAxisText {
    readonly offset: { readonly top: number; readonly left: number } | undefined;
}

const axisUnits = [
    'hundreds',
    'thousands',
    'tenThousands',
    'hundredThousands',
    'millions',
    'tenMillions',
    'hundredMillions',
    'billions',
    'trillions',
    'percentage',
] as const;

/** 坐标轴显示单位及其标签。 @public */
export interface ChartExAxisUnits {
    readonly unit: (typeof axisUnits)[number] | undefined;
    readonly unitsLabel: ChartExAxisText | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** 坐标轴主网格线或次网格线。 @public */
export interface ChartExGridlines {
    readonly spPr: DrawingShapeProperties | undefined;
    readonly extLst: readonly DrawingExtension[];
}

const tickMarkTypes = ['in', 'out', 'cross', 'none'] as const;

/** 坐标轴主刻度线或次刻度线。 @public */
export interface ChartExTickMarks {
    readonly type: (typeof tickMarkTypes)[number] | undefined;
    readonly extLst: readonly DrawingExtension[];
}

function readAxisText(
    r: ChartExReader,
    onOffset?: (value: NonNullable<ChartExAxisTitle['offset']>) => void,
): ChartExAxisText {
    let tx: ChartExText | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    const order = ['tx', 'spPr', 'txPr'];
    if (onOffset) order.push('offset');
    const extLst = r.children([...order, 'extLst'], (child) => {
        if (child.name === 'tx') tx = readText(r);
        if (child.name === 'spPr') spPr = readShapeProperties(r, child);
        if (child.name === 'txPr') txPr = readTextProperties(r);
        if (child.name === 'offset') {
            onOffset?.(readOffset(r, child));
            rejectCxChildren(r, child);
        }
    });
    return { tx, spPr, txPr, extLst };
}

function readTitle(r: ChartExReader): ChartExAxisTitle {
    let offset: ChartExAxisTitle['offset'];
    const text = readAxisText(r, (value) => {
        offset = value;
    });
    return { ...text, offset };
}

function readUnits(r: ChartExReader, tag: XmlStartTag): ChartExAxisUnits {
    const unit = r.optionalEnum(tag, 'unit', axisUnits);
    let unitsLabel: ChartExAxisText | undefined;
    const extLst = r.children(['unitsLabel', 'extLst'], () => {
        unitsLabel = readAxisText(r);
    });
    return { unit, unitsLabel, extLst };
}

function readGridlines(r: ChartExReader): ChartExGridlines {
    let spPr: DrawingShapeProperties | undefined;
    const extLst = r.children(['spPr', 'extLst'], (child) => {
        spPr = readShapeProperties(r, child);
    });
    return { spPr, extLst };
}

function readTicks(r: ChartExReader, tag: XmlStartTag): ChartExTickMarks {
    const type = r.optionalEnum(tag, 'type', tickMarkTypes);
    return { type, extLst: r.extensionsOnly() };
}

function readScaling(r: ChartExReader, child: XmlStartTag): ChartExScaling {
    function value(key: string, limits?: { minInclusive: number } | { minExclusive: number }) {
        const raw = child.attr(key);
        return raw === undefined || raw === 'auto'
            ? raw
            : parseChartDoubleValue(raw, key, r.path, limits);
    }
    if (child.name === 'catScaling')
        return {
            catScaling: { gapWidth: value('gapWidth', { minInclusive: 0 }) },
        };
    return {
        valScaling: {
            min: value('min'),
            max: value('max'),
            majorUnit: value('majorUnit', { minExclusive: 0 }),
            minorUnit: value('minorUnit', { minExclusive: 0 }),
        },
    };
}

export function readAxis(r: ChartExReader, tag: XmlStartTag): ChartExAxis {
    const id = r.uint(tag, 'id');
    const hidden = r.bool(tag, 'hidden');
    let scaling: ChartExScaling | undefined;
    let title: ChartExAxis['title'];
    let units: ChartExAxis['units'];
    let majorGridlines: ChartExAxis['majorGridlines'];
    let minorGridlines: ChartExAxis['minorGridlines'];
    let majorTickMarks: ChartExAxis['majorTickMarks'];
    let minorTickMarks: ChartExAxis['minorTickMarks'];
    let tickLabels: ChartExAxis['tickLabels'];
    let numFmt: ChartExAxis['numFmt'];
    let spPr: ChartExAxis['spPr'];
    let txPr: ChartExAxis['txPr'];
    const extLst = r.children(
        [
            ['catScaling', 'valScaling'],
            'title',
            'units',
            'majorGridlines',
            'minorGridlines',
            'majorTickMarks',
            'minorTickMarks',
            'tickLabels',
            'numFmt',
            'spPr',
            'txPr',
            'extLst',
        ],
        (child) => {
            if (child.name === 'catScaling' || child.name === 'valScaling') {
                scaling = readScaling(r, child);
            }
            if (child.name === 'title') title = readTitle(r);
            if (child.name === 'units') units = readUnits(r, child);
            if (child.name === 'majorGridlines') majorGridlines = readGridlines(r);
            if (child.name === 'minorGridlines') minorGridlines = readGridlines(r);
            if (child.name === 'majorTickMarks') majorTickMarks = readTicks(r, child);
            if (child.name === 'minorTickMarks') minorTickMarks = readTicks(r, child);
            if (child.name === 'tickLabels') tickLabels = { extLst: r.extensionsOnly() };
            if (child.name === 'numFmt') numFmt = readNumberFormat(r, child);
            if (child.name === 'spPr') spPr = readShapeProperties(r, child);
            if (child.name === 'txPr') txPr = readTextProperties(r);
        },
    );
    return {
        id,
        hidden,
        title,
        units,
        majorGridlines,
        minorGridlines,
        majorTickMarks,
        minorTickMarks,
        tickLabels,
        numFmt,
        spPr,
        txPr,
        extLst,
        ...(scaling ?? r.fail('Missing scaling in <cx:axis>')),
    };
}
