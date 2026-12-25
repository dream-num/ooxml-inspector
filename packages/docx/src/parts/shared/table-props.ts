import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    parseDecimalNumber,
    parseMeasurementOrPercent,
    parseOnOff,
    parseShortHex,
    parseTwipsMeasure,
} from '../../common/xml-attr.js';
import { type Border, readBorder } from './border.js';
import { type Shading, readShading } from './color.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    oneOf,
    optional,
    readEmpty,
    readOnOff,
    readSequence,
    required,
} from './reader.js';
import {
    type TrackChange,
    readEmptyTrackChange,
    readSnapshot,
    readTrackChange,
} from './track-change.js';

const TABLE_ORDER = [
    'tblStyle',
    'tblpPr',
    'tblOverlap',
    'bidiVisual',
    'tblStyleRowBandSize',
    'tblStyleColBandSize',
    'tblW',
    'jc',
    'tblCellSpacing',
    'tblInd',
    'tblBorders',
    'shd',
    'tblLayout',
    'tblCellMar',
    'tblLook',
    'tblCaption',
    'tblDescription',
    'tblPrChange',
];
const CELL_ORDER = [
    'cnfStyle',
    'tcW',
    'gridSpan',
    'hMerge',
    'vMerge',
    'tcBorders',
    'shd',
    'noWrap',
    'tcMar',
    'textDirection',
    'tcFitText',
    'vAlign',
    'hideMark',
    'headers',
    'cellIns',
    'cellDel',
    'cellMerge',
    'tcPrChange',
];
const MARGINS = ['top', 'start', 'left', 'bottom', 'end', 'right'] as const;
const TABLE_BORDERS = [...MARGINS, 'insideH', 'insideV'] as const;
const CELL_BORDERS = [...TABLE_BORDERS, 'tl2br', 'tr2bl'] as const;
const DIRECTIONS = ['tb', 'rl', 'lr', 'tbV', 'rlV', 'lrV'] as const;
const TRANSITIONAL_DIRECTIONS = [
    ...DIRECTIONS,
    'btLr',
    'lrTb',
    'lrTbV',
    'tbLrV',
    'tbRl',
    'tbRlV',
] as const;

interface TableWidth {
    /** 裸整数按 type 保留原编码。百分比与带单位长度保留后缀。 */
    readonly w: number | string | undefined;
    readonly type: 'nil' | 'pct' | 'dxa' | 'auto' | undefined;
}

type Sides<K extends string, T> = { readonly [P in K]: T | undefined };
type Margins = Sides<(typeof MARGINS)[number], TableWidth>;

/**
 * w:tblPr 声明，不合并样式、推导宽度或展开条件格式位掩码。
 * @public
 */
export interface TableProperties {
    readonly tblPrChange?: TrackChange & { readonly tblPr: Omit<TableProperties, 'tblPrChange'> };
    readonly tblStyle: string | undefined;
    readonly tblW: TableWidth | undefined;
    readonly jc: 'start' | 'center' | 'end' | 'left' | 'right' | undefined;
    readonly tblInd: TableWidth | undefined;
    readonly tblBorders: Sides<(typeof TABLE_BORDERS)[number], Border> | undefined;
    readonly shd: Shading | undefined;
    readonly tblLayout: { readonly type: 'fixed' | 'autofit' | undefined } | undefined;
    readonly tblCellMar: Margins | undefined;
    readonly tblLook:
        | {
              /** Transitional 两字节十六进制位掩码。 */
              readonly val: string | undefined;
              readonly firstRow: boolean | undefined;
              readonly lastRow: boolean | undefined;
              readonly firstColumn: boolean | undefined;
              readonly lastColumn: boolean | undefined;
              readonly noHBand: boolean | undefined;
              readonly noVBand: boolean | undefined;
          }
        | undefined;
}

/**
 * w:trPr 的行高和分页开关。
 * @public
 */
export interface TableRowProperties {
    readonly ins?: TrackChange;
    readonly del?: TrackChange;
    readonly trPrChange?: TrackChange & {
        readonly trPr: Omit<TableRowProperties, 'ins' | 'del' | 'trPrChange'>;
    };
    readonly trHeight:
        | {
              readonly val: number | string | undefined;
              readonly hRule: 'auto' | 'atLeast' | 'exact' | undefined;
          }
        | undefined;
    readonly tblHeader: boolean | undefined;
    readonly cantSplit: boolean | undefined;
}

/** 单元格修订。合并状态沿用 ST_AnnotationVMerge，不补默认值。 @public */
export type CellChange = TrackChange &
    (
        | { readonly type: 'cellIns' | 'cellDel' }
        | {
              readonly type: 'cellMerge';
              readonly vMerge?: 'cont' | 'rest';
              readonly vMergeOrig?: 'cont' | 'rest';
          }
    );

/**
 * w:tcPr 声明，不展开跨列或纵向合并组。
 * @public
 */
export interface TableCellProperties {
    readonly cellChange?: CellChange;
    readonly tcPrChange?: TrackChange & { readonly tcPr: Omit<TableCellProperties, 'tcPrChange'> };
    readonly tcW: TableWidth | undefined;
    readonly gridSpan: number | string | undefined;
    /** 省略元素为 undefined，空元素保留 { val: undefined }。 */
    readonly vMerge: { readonly val: 'restart' | 'continue' | undefined } | undefined;
    readonly tcBorders: Sides<(typeof CELL_BORDERS)[number], Border> | undefined;
    readonly shd: Shading | undefined;
    readonly noWrap: boolean | undefined;
    readonly tcMar: Margins | undefined;
    readonly textDirection: (typeof TRANSITIONAL_DIRECTIONS)[number] | undefined;
    readonly vAlign: 'top' | 'center' | 'both' | 'bottom' | undefined;
}

function readWidth(host: WordHost, tag: XmlStartTag): TableWidth {
    return {
        w: optional(host, tag, 'w', parseMeasurementOrPercent),
        type: optional(host, tag, 'type', oneOf(['nil', 'pct', 'dxa', 'auto'])),
    };
}

function readSides<K extends string, T>(
    r: XmlReader,
    host: WordHost,
    parent: string,
    order: readonly K[],
    read: (host: WordHost, tag: XmlStartTag) => T,
): Sides<K, T> {
    const sides = Object.fromEntries(order.map((name) => [name, undefined])) as Record<
        K,
        T | undefined
    >;
    readSequence(r, host, parent, order, (tag) => {
        const name = tag.name;
        if (host.isStrict && (name === 'left' || name === 'right'))
            invalid(host, `Unexpected <w:${name}> in Strict <w:${parent}>`);
        sides[name as K] = read(host, tag);
    });
    return sides;
}

export function readTableProperties(
    r: XmlReader,
    host: WordHost,
    kind: 'CT_TblPr' | 'CT_TblPrBase' = 'CT_TblPr',
): TableProperties {
    const props: Mutable<TableProperties> = {
        tblStyle: undefined,
        tblW: undefined,
        jc: undefined,
        tblInd: undefined,
        tblBorders: undefined,
        shd: undefined,
        tblLayout: undefined,
        tblCellMar: undefined,
        tblLook: undefined,
    };
    readSequence(r, host, 'tblPr', TABLE_ORDER, (tag) => {
        const name = tag.name;
        switch (name) {
            case 'tblPrChange':
                if (kind === 'CT_TblPrBase')
                    invalid(host, 'Unexpected <w:tblPrChange> in CT_TblPrBase');
                props.tblPrChange = {
                    ...readTrackChange(host, tag),
                    tblPr: readSnapshot(r, host, 'tblPr', () =>
                        readTableProperties(r, host, 'CT_TblPrBase'),
                    ),
                };
                break;
            case 'tblStyle':
                props.tblStyle = required(host, tag, 'val', String);
                break;
            case 'tblW':
            case 'tblInd':
                props[name] = readWidth(host, tag);
                break;
            case 'jc':
                props.jc = required(
                    host,
                    tag,
                    'val',
                    host.isStrict
                        ? oneOf(['center', 'start', 'end'])
                        : oneOf(['center', 'start', 'end', 'left', 'right']),
                );
                break;
            case 'tblBorders':
                props.tblBorders = readSides(r, host, name, TABLE_BORDERS, readBorder);
                break;
            case 'shd':
                props.shd = readShading(host, tag);
                break;
            case 'tblLayout':
                props.tblLayout = {
                    type: optional(host, tag, 'type', oneOf(['fixed', 'autofit'])),
                };
                break;
            case 'tblCellMar':
                props.tblCellMar = readSides(r, host, name, MARGINS, readWidth);
                break;
            case 'tblLook':
                if (host.isStrict && tag.attr('val', host.ns) !== undefined)
                    invalid(host, 'Unexpected w:val on Strict <w:tblLook>');
                props.tblLook = {
                    val: optional(host, tag, 'val', parseShortHex),
                    firstRow: optional(host, tag, 'firstRow', parseOnOff),
                    lastRow: optional(host, tag, 'lastRow', parseOnOff),
                    firstColumn: optional(host, tag, 'firstColumn', parseOnOff),
                    lastColumn: optional(host, tag, 'lastColumn', parseOnOff),
                    noHBand: optional(host, tag, 'noHBand', parseOnOff),
                    noVBand: optional(host, tag, 'noVBand', parseOnOff),
                };
                break;
        }
    });
    return props;
}

const ROW_CHANGES = ['ins', 'del', 'trPrChange'];

/** CT_TrPrBase 是无序选择，修订标记只能在基础属性之后按序出现。 */
export function readTableRowProperties(
    r: XmlReader,
    host: WordHost,
    kind: 'CT_TrPr' | 'CT_TrPrBase' = 'CT_TrPr',
): TableRowProperties {
    const props: Mutable<TableRowProperties> = {
        trHeight: undefined,
        tblHeader: undefined,
        cantSplit: undefined,
    };
    let last = -1;
    r.readChildren((tag) => {
        if (tag.namespace !== host.ns) return;
        const name = tag.name;
        const change = ROW_CHANGES.indexOf(name);
        if ((kind === 'CT_TrPrBase' && change >= 0) || (last >= 0 && change <= last))
            invalid(host, `Unexpected <w:${name}> in <w:trPr>`);
        last = change;
        switch (name) {
            case 'ins':
            case 'del':
                props[name] = readEmptyTrackChange(r, host, tag);
                break;
            case 'trPrChange':
                props.trPrChange = {
                    ...readTrackChange(host, tag),
                    trPr: readSnapshot(r, host, 'trPr', () =>
                        readTableRowProperties(r, host, 'CT_TrPrBase'),
                    ),
                };
                break;
            case 'trHeight':
                if (props.trHeight !== undefined)
                    invalid(host, 'Duplicate <w:trHeight> in <w:trPr>');
                props.trHeight = {
                    val: optional(host, tag, 'val', parseTwipsMeasure),
                    hRule: optional(host, tag, 'hRule', oneOf(['auto', 'exact', 'atLeast'])),
                };
                break;
            case 'tblHeader':
            case 'cantSplit':
                if (props[name] !== undefined) invalid(host, `Duplicate <w:${name}> in <w:trPr>`);
                props[name] = readOnOff(host, tag);
                break;
        }
    });
    return props;
}

function readCellChange(
    r: XmlReader,
    host: WordHost,
    tag: XmlStartTag,
    type: CellChange['type'],
): CellChange {
    if (type !== 'cellMerge') return { type, ...readEmptyTrackChange(r, host, tag) };
    const change = readTrackChange(host, tag);
    const state = oneOf(['cont', 'rest']);
    const vMerge = optional(host, tag, 'vMerge', state);
    const vMergeOrig = optional(host, tag, 'vMergeOrig', state);
    readEmpty(r, host, type);
    return {
        type,
        ...change,
        ...(vMerge !== undefined && { vMerge }),
        ...(vMergeOrig !== undefined && { vMergeOrig }),
    };
}

export function readTableCellProperties(
    r: XmlReader,
    host: WordHost,
    kind: 'CT_TcPr' | 'CT_TcPrInner' = 'CT_TcPr',
): TableCellProperties {
    const props: Mutable<TableCellProperties> = {
        tcW: undefined,
        gridSpan: undefined,
        vMerge: undefined,
        tcBorders: undefined,
        shd: undefined,
        noWrap: undefined,
        tcMar: undefined,
        textDirection: undefined,
        vAlign: undefined,
    };
    readSequence(r, host, 'tcPr', CELL_ORDER, (tag) => {
        const name = tag.name;
        switch (name) {
            case 'tcW':
                props.tcW = readWidth(host, tag);
                break;
            case 'gridSpan':
                props.gridSpan = required(host, tag, 'val', parseDecimalNumber);
                break;
            case 'hMerge':
                if (host.isStrict) invalid(host, 'Unexpected <w:hMerge> in Strict <w:tcPr>');
                break;
            case 'vMerge':
                props.vMerge = { val: optional(host, tag, 'val', oneOf(['restart', 'continue'])) };
                break;
            case 'tcBorders':
                props.tcBorders = readSides(r, host, name, CELL_BORDERS, readBorder);
                break;
            case 'shd':
                props.shd = readShading(host, tag);
                break;
            case 'noWrap':
                props.noWrap = readOnOff(host, tag);
                break;
            case 'tcMar':
                props.tcMar = readSides(r, host, name, MARGINS, readWidth);
                break;
            case 'textDirection':
                props.textDirection = required(
                    host,
                    tag,
                    'val',
                    oneOf(host.isStrict ? DIRECTIONS : TRANSITIONAL_DIRECTIONS),
                );
                break;
            case 'vAlign':
                props.vAlign = required(
                    host,
                    tag,
                    'val',
                    oneOf(['top', 'center', 'both', 'bottom']),
                );
                break;
            case 'cellIns':
            case 'cellDel':
            case 'cellMerge':
                if (props.cellChange) invalid(host, `Unexpected <w:${name}> in <w:tcPr>`);
                props.cellChange = readCellChange(r, host, tag, name);
                break;
            case 'tcPrChange':
                if (kind === 'CT_TcPrInner') invalid(host, 'Nested <w:tcPrChange>');
                props.tcPrChange = {
                    ...readTrackChange(host, tag),
                    tcPr: readSnapshot(r, host, 'tcPr', () =>
                        readTableCellProperties(r, host, 'CT_TcPrInner'),
                    ),
                };
                break;
        }
    });
    return props;
}
