import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseChartDoubleValue } from '../chart/values.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { DRAWINGML_MAIN_NS, OFFICE_REL_NS } from '../common/namespace.js';
import { trimXmlWs } from '../common/values.js';
import { readDrawingTextBody } from '../main/text-body.js';
import type { DrawingTextBody } from '../main/text-body.js';
import type { ChartExReader } from './reader.js';

const stringTypes = ['cat', 'colorStr', 'entityId'] as const;
const numericTypes = ['val', 'x', 'y', 'size', 'colorVal'] as const;

/** ChartEx 公式原文与显式方向。 @public */
export interface ChartExFormula {
    readonly text: string;
    readonly dir: 'col' | 'row' | undefined;
}

/** ChartEx 数据层，声明数量与实际点列分开保留。 @public */
export interface ChartExLevel<T extends string | number> {
    readonly ptCount: number;
    readonly name: string | undefined;
    readonly formatCode: string | undefined;
    readonly points: readonly { readonly idx: number; readonly value: T }[];
}

/** ChartEx 的字符串或数值维度。 @public */
export type ChartExDimension = {
    readonly f: ChartExFormula | undefined;
    readonly nf: ChartExFormula | undefined;
} & (
    | {
          readonly kind: 'strDim';
          readonly type: (typeof stringTypes)[number];
          readonly levels: readonly ChartExLevel<string>[];
      }
    | {
          readonly kind: 'numDim';
          readonly type: (typeof numericTypes)[number];
          readonly levels: readonly ChartExLevel<number>[];
      }
);

/** ChartEx 数据集及可选的外部数据引用。 @public */
export interface ChartExChartData {
    readonly extLst: readonly DrawingExtension[];
    readonly externalData:
        | { readonly rId: string; readonly autoUpdate: boolean | undefined }
        | undefined;
    readonly data: readonly {
        readonly id: number;
        readonly extLst: readonly DrawingExtension[];
        readonly dimensions: readonly ChartExDimension[];
    }[];
}

/** 系列名称或标题的文本来源。 @public */
export type ChartExText =
    | {
          readonly txData: {
              readonly f: ChartExFormula | undefined;
              readonly v: string | undefined;
          };
      }
    | { readonly rich: DrawingTextBody };

function formula(r: ChartExReader, tag: XmlStartTag): ChartExFormula {
    return { dir: r.optionalEnum(tag, 'dir', ['col', 'row']), text: r.xml.readText() };
}

export function readText(r: ChartExReader): ChartExText {
    let text: ChartExText | undefined;
    r.children([['txData', 'rich']], (child) => {
        if (child.name === 'rich') {
            text = { rich: readDrawingTextBody(r.xml, DRAWINGML_MAIN_NS, 'INVALID_CHART', r.path) };
            return;
        }
        let f: ChartExFormula | undefined;
        let v: string | undefined;
        r.children(['f', 'v'], (tag) => {
            if (tag.name === 'f') f = formula(r, tag);
            else v = r.xml.readText();
        });
        if (!f && v === undefined) r.fail('Missing f or v in <cx:txData>');
        text = { txData: { f, v } };
    });
    return text ?? r.fail('Missing txData or rich in <cx:tx>');
}

function readLevels<T extends number | string>(
    r: ChartExReader,
    convert: (value: string) => T,
    numeric: boolean,
) {
    let f: ChartExFormula | undefined;
    let nf: ChartExFormula | undefined;
    const levels: ChartExLevel<T>[] = [];
    r.children(
        ['f', 'nf', 'lvl'],
        (tag) => {
            if (tag.name === 'f') f = formula(r, tag);
            else if (tag.name === 'nf') {
                if (!f) r.fail('Missing <cx:f> before <cx:nf>');
                nf = formula(r, tag);
            } else {
                const ptCount = r.uint(tag, 'ptCount');
                const name = tag.attr('name');
                const formatCode = numeric ? tag.attr('formatCode') : undefined;
                const points: { idx: number; value: T }[] = [];
                r.children(
                    ['pt'],
                    (pt) => {
                        points.push({ idx: r.uint(pt, 'idx'), value: convert(r.xml.readText()) });
                    },
                    ['pt'],
                );
                levels.push({ ptCount, name, formatCode, points });
            }
        },
        ['lvl'],
    );
    if (!f && !levels.length) r.fail('Missing formula or levels in ChartEx dimension');
    return { f, nf, levels };
}

function dimension(r: ChartExReader, tag: XmlStartTag): ChartExDimension {
    const type = r.required(tag, 'type');
    if (tag.name === 'numDim') {
        return {
            kind: 'numDim',
            type: r.enum(type, numericTypes, 'numDim type'),
            ...readLevels(r, (raw) => parseChartDoubleValue(raw, 'cx:pt', r.path), true),
        };
    }
    return {
        kind: 'strDim',
        type: r.enum(type, stringTypes, 'strDim type'),
        ...readLevels(r, (raw) => raw, false),
    };
}

export function readChartData(r: ChartExReader): ChartExChartData {
    const data: ChartExChartData['data'][number][] = [];
    const ids = new Set<number>();
    let externalData: ChartExChartData['externalData'];
    const extLst = r.children(
        ['externalData', 'data', 'extLst'],
        (tag) => {
            if (tag.name === 'externalData') {
                const rId = tag.attr('id', OFFICE_REL_NS);
                if (rId === undefined || !trimXmlWs(rId))
                    return r.fail('Missing r:id on <cx:externalData>');
                externalData = { rId, autoUpdate: r.bool(tag, 'autoUpdate') };
            } else if (tag.name === 'data') {
                const id = r.uint(tag, 'id');
                if (ids.has(id)) r.fail(`Duplicate <cx:data> id ${id}`);
                ids.add(id);
                const dimensions: ChartExDimension[] = [];
                const dataExtLst = r.children(
                    [['numDim', 'strDim'], 'extLst'],
                    (child) => {
                        dimensions.push(dimension(r, child));
                    },
                    ['numDim', 'strDim'],
                );
                if (!dimensions.length) r.fail('Missing dimensions in <cx:data>');
                data.push({ id, dimensions, extLst: dataExtLst });
            }
        },
        ['data'],
    );
    if (!data.length) r.fail('Missing data in <cx:chartData>');
    return { externalData, data, extLst };
}

/** 仪表板绑定与原始文本资源。 @public */
export interface ChartExDashboard {
    readonly entrypoint: string;
    readonly extLst: readonly DrawingExtension[];
    readonly bindings: {
        readonly extLst: readonly DrawingExtension[];
        readonly items: readonly {
            readonly id: number;
            readonly name: string;
            readonly type: ChartExDimension['type'];
        }[];
    };
    readonly artifacts: {
        readonly extLst: readonly DrawingExtension[];
        readonly items: readonly {
            readonly name: string;
            readonly type: 'html';
            readonly source: string | undefined;
            readonly text: string;
        }[];
    };
}

export function readDashboard(r: ChartExReader, tag: XmlStartTag): ChartExDashboard {
    const entrypoint = r.required(tag, 'entrypoint');
    let bindings: ChartExDashboard['bindings'] | undefined;
    let artifacts: ChartExDashboard['artifacts'] | undefined;
    const extLst = r.children(['bindings', 'artifacts', 'extLst'], (child) => {
        if (child.name === 'bindings') {
            const items: ChartExDashboard['bindings']['items'][number][] = [];
            const extensions = r.children(
                ['binding', 'extLst'],
                (item) => {
                    items.push({
                        id: r.uint(item, 'id'),
                        name: r.required(item, 'name'),
                        type: r.enum(
                            r.required(item, 'type'),
                            [...numericTypes, ...stringTypes],
                            'binding type',
                        ),
                    });
                },
                ['binding'],
            );
            bindings = { items, extLst: extensions };
        } else {
            const items: ChartExDashboard['artifacts']['items'][number][] = [];
            const extensions = r.children(
                ['artifact', 'extLst'],
                (item) => {
                    items.push({
                        name: r.required(item, 'name'),
                        type: r.enum(r.required(item, 'type'), ['html'], 'artifact type'),
                        source: item.attr('source'),
                        text: r.xml.readText(),
                    });
                },
                ['artifact'],
            );
            if (!items.length) r.fail('Missing artifact in <cx:artifacts>');
            artifacts = { items, extLst: extensions };
        }
    });
    return {
        entrypoint,
        bindings: bindings ?? r.fail('Missing <cx:bindings>'),
        artifacts: artifacts ?? r.fail('Missing <cx:artifacts>'),
        extLst,
    };
}
