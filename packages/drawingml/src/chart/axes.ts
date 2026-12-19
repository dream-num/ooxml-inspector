import type { XmlReader } from '@ooxml-inspector/xml';

import { DrawingMlError } from '../errors.js';
import { readDrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import { readDrawingTextBody } from '../main/text-body.js';
import type { DrawingTextBody } from '../main/text-body.js';
import { readChartTitle, readChartTx } from './data.js';
import type { ChartTitle, ChartTx } from './data.js';
import {
    readChartAxisId,
    readChartBoolean,
    readChartDouble,
    readChartEnum,
    readChartLayout,
    readChartLines,
    readChartNumFmt,
    readChartPercent,
    readChartUnsignedInt,
} from './values.js';
import type { ChartLayout, ChartLines, ChartNumFmt } from './values.js';

/**
 * 坐标轴缩放设置（`<c:scaling>`，`CT_Scaling`，ECMA-376 Part 1 §21.2.2.164）。
 * @public
 */
export interface ChartAxisScaling {
    readonly logBase: number | undefined;
    readonly orientation: 'maxMin' | 'minMax' | undefined;
    readonly max: number | undefined;
    readonly min: number | undefined;
}

/**
 * 内置显示单位（`ST_BuiltInUnit`，ECMA-376 Part 1 §21.2.3.4）。
 * @public
 */
export type ChartBuiltInUnit =
    | 'hundreds'
    | 'thousands'
    | 'tenThousands'
    | 'hundredThousands'
    | 'millions'
    | 'tenMillions'
    | 'hundredMillions'
    | 'billions'
    | 'trillions';

/**
 * 数值轴显示单位（`<c:dispUnits>`，`CT_DispUnits`，ECMA-376 Part 1 §21.2.2.45）。
 * @public
 */
export interface ChartDisplayUnits {
    readonly custUnit: number | undefined;
    readonly builtInUnit: ChartBuiltInUnit | undefined;
    readonly dispUnitsLbl: ChartDisplayUnitsLabel | undefined;
}

/**
 * 数值轴显示单位标签（`CT_DispUnitsLbl`，ECMA-376 第四版 Part 1 §21.2.2.46）。
 * @public
 */
export interface ChartDisplayUnitsLabel {
    readonly layout: ChartLayout | undefined;
    readonly tx: ChartTx | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
}

/**
 * 坐标轴公共字段（`EG_AxShared`，ECMA-376 Part 1 §21.2.2）。
 * @public
 */
export interface ChartAxisBase {
    readonly axId: number;
    readonly scaling: ChartAxisScaling;
    readonly delete: boolean | undefined;
    readonly axPos: 'b' | 'l' | 'r' | 't';
    readonly majorGridlines: ChartLines | undefined;
    readonly minorGridlines: ChartLines | undefined;
    readonly title: ChartTitle | undefined;
    readonly numFmt: ChartNumFmt | undefined;
    readonly majorTickMark: 'cross' | 'in' | 'none' | 'out' | undefined;
    readonly minorTickMark: 'cross' | 'in' | 'none' | 'out' | undefined;
    readonly tickLblPos: 'high' | 'low' | 'nextTo' | 'none' | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
    readonly crossAx: number;
    readonly crosses: 'autoZero' | 'max' | 'min' | undefined;
    readonly crossesAt: number | undefined;
}

/**
 * 图表坐标轴（`catAx` / `valAx` / `dateAx` / `serAx`，ECMA-376 Part 1 §21.2.2）。
 * @public
 */
export type ChartAxis =
    | (ChartAxisBase & {
          readonly type: 'catAx';
          readonly auto: boolean | undefined;
          readonly lblAlgn: 'ctr' | 'l' | 'r' | undefined;
          readonly lblOffset: number | undefined;
          readonly tickLblSkip: number | undefined;
          readonly tickMarkSkip: number | undefined;
          readonly noMultiLvlLbl: boolean | undefined;
      })
    | (ChartAxisBase & {
          readonly type: 'valAx';
          readonly crossBetween: 'between' | 'midCat' | undefined;
          readonly majorUnit: number | undefined;
          readonly minorUnit: number | undefined;
          readonly dispUnits: ChartDisplayUnits | undefined;
      })
    | (ChartAxisBase & {
          readonly type: 'dateAx';
          readonly auto: boolean | undefined;
          readonly lblOffset: number | undefined;
          readonly baseTimeUnit: 'days' | 'months' | 'years' | undefined;
          readonly majorUnit: number | undefined;
          readonly majorTimeUnit: 'days' | 'months' | 'years' | undefined;
          readonly minorUnit: number | undefined;
          readonly minorTimeUnit: 'days' | 'months' | 'years' | undefined;
      })
    | (ChartAxisBase & {
          readonly type: 'serAx';
          readonly tickLblSkip: number | undefined;
          readonly tickMarkSkip: number | undefined;
      });

const ORIENTATIONS = new Set<string>(['maxMin', 'minMax']);
const AX_POS = new Set<string>(['b', 'l', 'r', 't']);
const TICK_MARKS = new Set<string>(['cross', 'in', 'none', 'out']);
const TICK_LBL_POS = new Set<string>(['high', 'low', 'nextTo', 'none']);
const CROSSES = new Set<string>(['autoZero', 'max', 'min']);
const LBL_ALGN = new Set<string>(['ctr', 'l', 'r']);
const CROSS_BETWEEN = new Set<string>(['between', 'midCat']);
const TIME_UNITS = new Set<string>(['days', 'months', 'years']);
const BUILT_IN_UNITS = new Set<string>([
    'hundreds',
    'thousands',
    'tenThousands',
    'hundredThousands',
    'millions',
    'tenMillions',
    'hundredMillions',
    'billions',
    'trillions',
]);

function readScaling(r: XmlReader, cNs: string, partPath: string): ChartAxisScaling {
    let logBase: number | undefined;
    let orientation: 'maxMin' | 'minMax' | undefined;
    let max: number | undefined;
    let min: number | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:scaling> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };
        switch (child.name) {
            case 'logBase':
                advance(1);
                logBase = readChartDouble(child, '<c:logBase>', partPath, {
                    minInclusive: 2,
                    maxInclusive: 1000,
                });
                return;
            case 'orientation':
                advance(2);
                orientation = readChartEnum(
                    child,
                    ORIENTATIONS,
                    '<c:orientation>',
                    partPath,
                    'minMax',
                );
                return;
            case 'max':
                advance(3);
                max = readChartDouble(child, '<c:max>', partPath);
                return;
            case 'min':
                advance(4);
                min = readChartDouble(child, '<c:min>', partPath);
                return;
            case 'extLst':
                advance(5);
                return;
        }
    });

    return { logBase, orientation, max, min };
}

function readDispUnits(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartDisplayUnits {
    let custUnit: number | undefined;
    let builtInUnit: ChartBuiltInUnit | undefined;
    let dispUnitsLbl: ChartDisplayUnitsLabel | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        if (child.name === 'custUnit') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Conflicting or duplicate <c:custUnit> in <c:dispUnits> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            custUnit = readChartDouble(child, '<c:custUnit>', partPath);
            return;
        }
        if (child.name === 'builtInUnit') {
            if (stage >= 1) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Conflicting or duplicate <c:builtInUnit> in <c:dispUnits> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 1;
            builtInUnit = readChartEnum<ChartBuiltInUnit>(
                child,
                BUILT_IN_UNITS,
                '<c:builtInUnit>',
                partPath,
                'thousands',
            );
            return;
        }
        if (child.name === 'dispUnitsLbl') {
            if (stage >= 2) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:dispUnitsLbl> in <c:dispUnits> in ${partPath}`,
                    { path: partPath },
                );
            }
            dispUnitsLbl = readDispUnitsLabel(r, cNs, dmlNs, partPath);
            stage = 2;
            return;
        }
        if (child.name === 'extLst') {
            if (stage >= 3) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate <c:extLst> in <c:dispUnits> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = 3;
        }
    });

    if (custUnit === undefined && builtInUnit === undefined) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:dispUnits> requires <c:custUnit> or <c:builtInUnit> in ${partPath}`,
            { path: partPath },
        );
    }
    return { custUnit, builtInUnit, dispUnitsLbl };
}

function readDispUnitsLabel(
    r: XmlReader,
    cNs: string,
    dmlNs: string,
    partPath: string,
): ChartDisplayUnitsLabel {
    let layout: ChartLayout | undefined;
    let tx: ChartTx | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let stage = 0;
    r.readChildren((child) => {
        if (child.namespace !== cNs) return;
        if (child.name === 'layout' && stage < 1) {
            layout = readChartLayout(r, cNs, partPath);
            stage = 1;
        } else if (child.name === 'tx' && stage < 2) {
            tx = readChartTx(r, cNs, dmlNs, partPath);
            stage = 2;
        } else if (child.name === 'spPr' && stage < 3) {
            spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
            stage = 3;
        } else if (child.name === 'txPr' && stage < 4) {
            txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
            stage = 4;
        } else {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Unexpected or out-of-order <c:${child.name}> in <c:dispUnitsLbl> in ${partPath}`,
                { path: partPath },
            );
        }
    });
    return { layout, tx, spPr, txPr };
}

export function readChartAxis(
    r: XmlReader,
    axisType: ChartAxis['type'],
    cNs: string,
    dmlNs: string,
    isStrict: boolean,
    partPath: string,
): ChartAxis {
    let axId: number | undefined;
    let scaling: ChartAxisScaling | undefined;
    let deleted: boolean | undefined;
    let axPos: 'b' | 'l' | 'r' | 't' | undefined;
    let majorGridlines: ChartLines | undefined;
    let minorGridlines: ChartLines | undefined;
    let title: ChartTitle | undefined;
    let numFmt: ChartNumFmt | undefined;
    let majorTickMark: 'cross' | 'in' | 'none' | 'out' | undefined;
    let minorTickMark: 'cross' | 'in' | 'none' | 'out' | undefined;
    let tickLblPos: 'high' | 'low' | 'nextTo' | 'none' | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let crossAx: number | undefined;
    let crosses: 'autoZero' | 'max' | 'min' | undefined;
    let crossesAt: number | undefined;

    // Axis-specific fields
    let auto: boolean | undefined;
    let lblAlgn: 'ctr' | 'l' | 'r' | undefined;
    let lblOffset: number | undefined;
    let tickLblSkip: number | undefined;
    let tickMarkSkip: number | undefined;
    let noMultiLvlLbl: boolean | undefined;
    let crossBetween: 'between' | 'midCat' | undefined;
    let majorUnit: number | undefined;
    let minorUnit: number | undefined;
    let dispUnits: ChartDisplayUnits | undefined;
    let baseTimeUnit: 'days' | 'months' | 'years' | undefined;
    let majorTimeUnit: 'days' | 'months' | 'years' | undefined;
    let minorTimeUnit: 'days' | 'months' | 'years' | undefined;

    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== cNs) {
            return;
        }
        const advance = (next: number) => {
            if (stage >= next) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Duplicate or out-of-order <c:${child.name}> in <c:${axisType}> in ${partPath}`,
                    { path: partPath },
                );
            }
            stage = next;
        };

        // Shared EG_AxShared (stages 1..15)
        switch (child.name) {
            case 'axId':
                advance(1);
                axId = readChartAxisId(child, '<c:axId>', partPath);
                return;
            case 'scaling':
                advance(2);
                scaling = readScaling(r, cNs, partPath);
                return;
            case 'delete':
                advance(3);
                deleted = readChartBoolean(child, '<c:delete>', partPath);
                return;
            case 'axPos':
                advance(4);
                axPos = readChartEnum<'b' | 'l' | 'r' | 't'>(child, AX_POS, '<c:axPos>', partPath);
                return;
            case 'majorGridlines':
                advance(5);
                majorGridlines = readChartLines(r, cNs, dmlNs, partPath);
                return;
            case 'minorGridlines':
                advance(6);
                minorGridlines = readChartLines(r, cNs, dmlNs, partPath);
                return;
            case 'title':
                advance(7);
                title = readChartTitle(r, cNs, dmlNs, partPath);
                return;
            case 'numFmt':
                advance(8);
                numFmt = readChartNumFmt(child, partPath);
                return;
            case 'majorTickMark':
                advance(9);
                majorTickMark = readChartEnum(
                    child,
                    TICK_MARKS,
                    '<c:majorTickMark>',
                    partPath,
                    'cross',
                );
                return;
            case 'minorTickMark':
                advance(10);
                minorTickMark = readChartEnum(
                    child,
                    TICK_MARKS,
                    '<c:minorTickMark>',
                    partPath,
                    'cross',
                );
                return;
            case 'tickLblPos':
                advance(11);
                tickLblPos = readChartEnum(
                    child,
                    TICK_LBL_POS,
                    '<c:tickLblPos>',
                    partPath,
                    'nextTo',
                );
                return;
            case 'spPr':
                advance(12);
                spPr = readDrawingShapeProperties(r, child, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'txPr':
                advance(13);
                txPr = readDrawingTextBody(r, dmlNs, 'INVALID_CHART', partPath);
                return;
            case 'crossAx':
                advance(14);
                crossAx = readChartAxisId(child, '<c:crossAx>', partPath);
                return;
            case 'crosses':
                advance(15);
                crosses = readChartEnum<'autoZero' | 'max' | 'min'>(
                    child,
                    CROSSES,
                    '<c:crosses>',
                    partPath,
                );
                return;
            case 'crossesAt':
                advance(15);
                crossesAt = readChartDouble(child, '<c:crossesAt>', partPath);
                return;
            case 'extLst':
                advance(99);
                return;
        }

        // Axis-specific trailing elements (stages 20+)
        if (axisType === 'catAx') {
            switch (child.name) {
                case 'auto':
                    advance(20);
                    auto = readChartBoolean(child, '<c:auto>', partPath);
                    return;
                case 'lblAlgn':
                    advance(21);
                    lblAlgn = readChartEnum<'ctr' | 'l' | 'r'>(
                        child,
                        LBL_ALGN,
                        '<c:lblAlgn>',
                        partPath,
                    );
                    return;
                case 'lblOffset':
                    advance(22);
                    lblOffset = readChartPercent(
                        child,
                        isStrict,
                        '<c:lblOffset>',
                        partPath,
                        0,
                        1000,
                        100,
                    );
                    return;
                case 'tickLblSkip':
                    advance(23);
                    tickLblSkip = readChartUnsignedInt(child, '<c:tickLblSkip>', partPath, 1);
                    return;
                case 'tickMarkSkip':
                    advance(24);
                    tickMarkSkip = readChartUnsignedInt(child, '<c:tickMarkSkip>', partPath, 1);
                    return;
                case 'noMultiLvlLbl':
                    advance(25);
                    noMultiLvlLbl = readChartBoolean(child, '<c:noMultiLvlLbl>', partPath);
                    return;
                default:
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Unexpected element <c:${child.name}> in <c:catAx> in ${partPath}`,
                        { path: partPath },
                    );
            }
        }
        if (axisType === 'valAx') {
            switch (child.name) {
                case 'crossBetween':
                    advance(20);
                    crossBetween = readChartEnum<'between' | 'midCat'>(
                        child,
                        CROSS_BETWEEN,
                        '<c:crossBetween>',
                        partPath,
                    );
                    return;
                case 'majorUnit':
                    advance(21);
                    majorUnit = readChartDouble(child, '<c:majorUnit>', partPath, {
                        minExclusive: 0,
                    });
                    return;
                case 'minorUnit':
                    advance(22);
                    minorUnit = readChartDouble(child, '<c:minorUnit>', partPath, {
                        minExclusive: 0,
                    });
                    return;
                case 'dispUnits':
                    advance(23);
                    dispUnits = readDispUnits(r, cNs, dmlNs, partPath);
                    return;
                default:
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Unexpected element <c:${child.name}> in <c:valAx> in ${partPath}`,
                        { path: partPath },
                    );
            }
        }
        if (axisType === 'dateAx') {
            switch (child.name) {
                case 'auto':
                    advance(20);
                    auto = readChartBoolean(child, '<c:auto>', partPath);
                    return;
                case 'lblOffset':
                    advance(21);
                    lblOffset = readChartPercent(
                        child,
                        isStrict,
                        '<c:lblOffset>',
                        partPath,
                        0,
                        1000,
                        100,
                    );
                    return;
                case 'baseTimeUnit':
                    advance(22);
                    baseTimeUnit = readChartEnum(
                        child,
                        TIME_UNITS,
                        '<c:baseTimeUnit>',
                        partPath,
                        'days',
                    );
                    return;
                case 'majorUnit':
                    advance(23);
                    majorUnit = readChartDouble(child, '<c:majorUnit>', partPath, {
                        minExclusive: 0,
                    });
                    return;
                case 'majorTimeUnit':
                    advance(24);
                    majorTimeUnit = readChartEnum(
                        child,
                        TIME_UNITS,
                        '<c:majorTimeUnit>',
                        partPath,
                        'days',
                    );
                    return;
                case 'minorUnit':
                    advance(25);
                    minorUnit = readChartDouble(child, '<c:minorUnit>', partPath, {
                        minExclusive: 0,
                    });
                    return;
                case 'minorTimeUnit':
                    advance(26);
                    minorTimeUnit = readChartEnum(
                        child,
                        TIME_UNITS,
                        '<c:minorTimeUnit>',
                        partPath,
                        'days',
                    );
                    return;
                default:
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        `Unexpected element <c:${child.name}> in <c:dateAx> in ${partPath}`,
                        { path: partPath },
                    );
            }
        }
        switch (child.name) {
            case 'tickLblSkip':
                advance(20);
                tickLblSkip = readChartUnsignedInt(child, '<c:tickLblSkip>', partPath, 1);
                return;
            case 'tickMarkSkip':
                advance(21);
                tickMarkSkip = readChartUnsignedInt(child, '<c:tickMarkSkip>', partPath, 1);
                return;
            default:
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Unexpected element <c:${child.name}> in <c:serAx> in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    if (
        axId === undefined ||
        scaling === undefined ||
        axPos === undefined ||
        crossAx === undefined
    ) {
        throw new DrawingMlError(
            'INVALID_CHART',
            `<c:${axisType}> requires <c:axId>, <c:scaling>, <c:axPos>, and <c:crossAx> in ${partPath}`,
            { path: partPath },
        );
    }

    const base: ChartAxisBase = {
        axId,
        scaling,
        delete: deleted,
        axPos,
        majorGridlines,
        minorGridlines,
        title,
        numFmt,
        majorTickMark,
        minorTickMark,
        tickLblPos,
        spPr,
        txPr,
        crossAx,
        crosses,
        crossesAt,
    };

    switch (axisType) {
        case 'catAx':
            return {
                ...base,
                type: 'catAx',
                auto,
                lblAlgn,
                lblOffset,
                tickLblSkip,
                tickMarkSkip,
                noMultiLvlLbl,
            };
        case 'valAx':
            return {
                ...base,
                type: 'valAx',
                crossBetween,
                majorUnit,
                minorUnit,
                dispUnits,
            };
        case 'dateAx':
            return {
                ...base,
                type: 'dateAx',
                auto,
                lblOffset,
                baseTimeUnit,
                majorUnit,
                majorTimeUnit,
                minorUnit,
                minorTimeUnit,
            };
        case 'serAx':
            return {
                ...base,
                type: 'serAx',
                tickLblSkip,
                tickMarkSkip,
            };
    }
}
