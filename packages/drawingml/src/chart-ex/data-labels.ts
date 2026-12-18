import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { ChartDataLabelPos } from '../chart/data.js';
import type { ChartNumFmt } from '../chart/values.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import type { DrawingShapeProperties } from '../main/shape-props.js';
import type { DrawingTextBody } from '../main/text-body.js';
import {
    readNumberFormat,
    readShapeProperties,
    readTextProperties,
    rejectCxChildren,
} from './formatting.js';
import type { ChartExReader } from './reader.js';

/** ChartEx 系列或单个数据点的标签属性，仅保留本层声明。 @public */
export interface ChartExDataLabelProperties {
    readonly pos: ChartDataLabelPos | undefined;
    readonly numFmt: ChartNumFmt | undefined;
    readonly spPr: DrawingShapeProperties | undefined;
    readonly txPr: DrawingTextBody | undefined;
    readonly visibility:
        | {
              readonly seriesName: boolean | undefined;
              readonly categoryName: boolean | undefined;
              readonly value: boolean | undefined;
          }
        | undefined;
    readonly separator: string | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** 单个数据点的标签声明，idx 保留原始索引。 @public */
export interface ChartExDataLabel extends ChartExDataLabelProperties {
    readonly idx: number;
}

/** 系列标签，按文件顺序分别保存单点设置和隐藏标签的索引。 @public */
export interface ChartExDataLabels extends ChartExDataLabelProperties {
    /** cx:dataLabel */
    readonly labels: readonly ChartExDataLabel[];
    /** cx:dataLabelHidden/@idx */
    readonly hiddenIndices: readonly number[];
}

const positions = ['bestFit', 'b', 'ctr', 'inBase', 'inEnd', 'l', 'outEnd', 'r', 't'] as const;
const properties = ['numFmt', 'spPr', 'txPr', 'visibility', 'separator'];
const pointOrder = [...properties, 'extLst'];
const collectionOrder = [...properties, 'dataLabel', 'dataLabelHidden', 'extLst'];

function readLabelProperties(
    r: ChartExReader,
    tag: XmlStartTag,
    points?: { labels: ChartExDataLabel[]; hiddenIndices: number[] },
): ChartExDataLabelProperties {
    const pos = r.optionalEnum(tag, 'pos', positions);
    let numFmt: ChartNumFmt | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txPr: DrawingTextBody | undefined;
    let visibility: ChartExDataLabelProperties['visibility'];
    let separator: string | undefined;
    const extLst = r.children(
        points ? collectionOrder : pointOrder,
        (child) => {
            switch (child.name) {
                case 'numFmt':
                    numFmt = readNumberFormat(r, child);
                    break;
                case 'spPr':
                    spPr = readShapeProperties(r, child);
                    break;
                case 'txPr':
                    txPr = readTextProperties(r);
                    break;
                case 'visibility':
                    visibility = {
                        seriesName: r.bool(child, 'seriesName'),
                        categoryName: r.bool(child, 'categoryName'),
                        value: r.bool(child, 'value'),
                    };
                    rejectCxChildren(r, child);
                    break;
                case 'separator':
                    separator = r.xml.readText();
                    break;
                case 'dataLabel':
                    points?.labels.push({
                        idx: r.uint(child, 'idx'),
                        ...readLabelProperties(r, child),
                    });
                    break;
                case 'dataLabelHidden':
                    points?.hiddenIndices.push(r.uint(child, 'idx'));
                    rejectCxChildren(r, child);
                    break;
            }
        },
        ['dataLabel', 'dataLabelHidden'],
    );
    return { pos, numFmt, spPr, txPr, visibility, separator, extLst };
}

export function readDataLabels(r: ChartExReader, tag: XmlStartTag): ChartExDataLabels {
    const labels: ChartExDataLabel[] = [];
    const hiddenIndices: number[] = [];
    const props = readLabelProperties(r, tag, { labels, hiddenIndices });
    return { ...props, labels, hiddenIndices };
}
