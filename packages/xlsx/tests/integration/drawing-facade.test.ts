import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { FDrawingGraphicFrame, openWorkbook } from '../../src/index.js';

function openNative(relPath: string) {
    return openWorkbook(
        readFileSync(new URL(`../fixtures/excel-native/${relPath}`, import.meta.url)),
    );
}

describe('Excel 原生样张绘图对象 Facade', () => {
    it('shapes-chart-picture.xlsx 暴露顶层形状、图表与图片并复用缓存', () => {
        const wb = openNative('drawing/shapes-chart-picture.xlsx');
        const ws = wb.worksheetAt(0);
        if (!ws) expect.fail('缺少工作表');

        const objects = ws.drawingObjects();
        expect(objects.map((o) => o.kind)).toEqual(['shape', 'graphicFrame', 'picture']);

        const shapes = ws.shapes();
        expect(shapes).toHaveLength(1);
        expect(shapes[0]?.name).toBe('Shape_1');
        expect(shapes[0]?.text()).toBe('Hello Drawing');
        expect(shapes[0]?.anchor?.type).toBe('twoCellAnchor');
        if (shapes[0]?.anchor?.type === 'twoCellAnchor') {
            expect(shapes[0].anchor.editAs).toBe('twoCell');
            expect(shapes[0].anchor.clientData.fLocksWithSheet).toBe(true);
            expect(shapes[0].anchor.clientData.fPrintsWithSheet).toBe(true);
        }

        const frame = objects[1];
        if (frame?.kind !== 'graphicFrame') expect.fail('缺少图表框架');
        expect(frame.chart()).toBe(ws.parts.charts()[0]);
        expect(frame.chartEx()).toBeUndefined();

        const pictures = ws.pictures();
        expect(pictures).toHaveLength(1);
        expect(pictures[0]?.name).toBe('Logo');
        expect(pictures[0]?.anchor?.type).toBe('twoCellAnchor');
        if (pictures[0]?.anchor?.type === 'twoCellAnchor') {
            expect(pictures[0].anchor.editAs).toBe('oneCell');
        }
        expect(pictures[0]?.imagePart()?.path).toBe('/xl/media/image1.png');
        expect(pictures[0]?.imageLink()).toBeUndefined();
    });

    it('chart-sheet.xlsx 在 FChartsheet 上对称暴露绘图对象与图表', () => {
        const wb = openNative('drawing/chart-sheet.xlsx');
        const cs = wb.chartsheet('ChartTab');
        if (!cs) expect.fail('缺少 ChartTab');

        const objects = cs.drawingObjects();
        expect(objects.map((o) => o.kind)).toEqual(['graphicFrame']);
        expect(cs.shapes()).toEqual([]);
        expect(cs.pictures()).toEqual([]);
        const frame = objects[0];
        if (frame?.kind !== 'graphicFrame') expect.fail('缺少图表框架');
        expect(frame.anchor?.type).toBe('absoluteAnchor');
        expect(frame.chart()).toBe(cs.parts.charts()[0]);
    });

    it('chartex-waterfall.xlsx 与 chartex-mixed.xlsx 的 cx1 分支命中 ChartEx 而非回退形状', () => {
        const waterfallWb = openNative('drawing/chartex-waterfall.xlsx');
        const waterfallWs = waterfallWb.worksheetAt(0);
        if (!waterfallWs) expect.fail('缺少瀑布图工作表');
        expect(waterfallWs.shapes()).toEqual([]);
        const waterfallObjs = waterfallWs.drawingObjects();
        expect(waterfallObjs.map((o) => o.kind)).toEqual(['graphicFrame']);
        if (waterfallObjs[0]?.kind === 'graphicFrame') {
            const chartEx = waterfallObjs[0].chartEx();
            expect(chartEx).toBe(waterfallWs.parts.chartExs()[0]);
            expect(waterfallObjs[0].chart()).toBeUndefined();
            if (chartEx) {
                expect(waterfallWb.parts.chartStyle(chartEx)).toBeDefined();
                expect(waterfallWb.parts.chartColorStyle(chartEx)).toBeDefined();
            }
        }

        const mixedWb = openNative('drawing/chartex-mixed.xlsx');
        const mixedWs = mixedWb.worksheetAt(0);
        if (!mixedWs) expect.fail('缺少混合图表工作表');
        const mixedObjs = mixedWs.drawingObjects();
        expect(mixedObjs.map((o) => o.kind)).toEqual(['graphicFrame', 'graphicFrame']);
        if (mixedObjs[0]?.kind === 'graphicFrame' && mixedObjs[1]?.kind === 'graphicFrame') {
            expect(mixedObjs[0].chart()).toBe(mixedWs.parts.charts()[0]);
            expect(mixedObjs[0].chartEx()).toBeUndefined();
            expect(mixedObjs[1].chart()).toBeUndefined();
            expect(mixedObjs[1].chartEx()).toBe(mixedWs.parts.chartExs()[0]);
        }
    });

    const original = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex';
    const may10 = 'http://schemas.microsoft.com/office/drawing/2016/5/10/chartex';
    const may13 = 'http://schemas.microsoft.com/office/drawing/2016/5/13/chartex';
    it.each([
        ['cx7', original, 'graphicFrame', 2],
        ['cx1', may10, 'graphicFrame', 2],
        ['cx7', may10, 'graphicFrame', 2],
        ['cx1', may13, 'graphicFrame', 2],
        ['cx7', may13, 'graphicFrame', 2],
        ['cx1', 'urn:unsupported:chart', 'shape', 0],
    ] as const)('瀑布图将 %s 绑定到 %s 时在原锚点选中 %s %i', (prefix, uri, kind, id) => {
        const files = unzipSync(
            readFileSync(
                new URL('../fixtures/excel-native/drawing/chartex-waterfall.xlsx', import.meta.url),
            ),
        );
        const path = 'xl/drawings/drawing1.xml';
        const drawing = files[path];
        if (!drawing) expect.fail('缺少瀑布图绘图部件');
        files[path] = strToU8(strFromU8(drawing).replace(original, uri).replaceAll('cx1', prefix));
        const ws = openWorkbook(zipSync(files)).worksheetAt(0);
        if (!ws) expect.fail('缺少瀑布图工作表');

        const objects = ws.drawingObjects();
        const anchor = ws.parts.drawing()?.anchors[0];
        expect(anchor).toMatchObject({
            type: 'twoCellAnchor',
            object: {
                type: 'alternateContent',
                choices: [
                    {
                        requires: prefix,
                        requiresNamespaces: [uri],
                        objects: [
                            {
                                type: 'graphicFrame',
                                cNvPr: { id: 2 },
                                graphic: { chartExRId: 'rId1' },
                            },
                        ],
                    },
                ],
                fallback: { objects: [{ type: 'sp', cNvPr: { id: 0 } }] },
            },
        });
        const charts = ws.parts.chartExs();
        expect(charts).toHaveLength(1);
        expect(charts[0]?.path).toBe('/xl/charts/chartEx1.xml');
        expect(objects).toMatchObject([{ kind, id }]);
        const [object] = objects;
        expect(object?.anchor?.partModel).toBe(anchor);
        if (kind === 'graphicFrame') {
            if (!(object instanceof FDrawingGraphicFrame)) expect.fail('缺少瀑布图框架');
            expect(object.chartEx()).toBe(charts[0]);
        }
    });

    it('chartex-series.xlsx 全部五幅 ChartEx（含 cx2 漏斗图）均命中 Choice', () => {
        const wb = openNative('drawing/chartex-series.xlsx');
        const ws = wb.worksheetAt(0);
        if (!ws) expect.fail('缺少五图工作表');
        expect(ws.shapes()).toEqual([]);
        const objects = ws.drawingObjects();
        expect(objects).toHaveLength(5);
        const resolved = objects.map((o) => {
            if (o.kind !== 'graphicFrame') expect.fail('expected graphicFrame');
            return o.chartEx();
        });
        expect(resolved).toEqual(ws.parts.chartExs());
    });

    it('checkbox-anchors.xlsx 的顶层 a14 锚点分支展开为三个复选框形状', () => {
        const wb = openNative('drawing/checkbox-anchors.xlsx');
        const ws = wb.worksheet('Empty');
        if (!ws) expect.fail('缺少 Empty 工作表');
        const shapes = ws.shapes();
        expect(shapes.map((s) => s.name)).toEqual(['Flag', 'Second', 'Third']);
        expect(
            shapes.map((s) => (s.anchor?.type === 'twoCellAnchor' ? s.anchor.from.row : undefined)),
        ).toEqual([2, 4, 6]);
    });

    it('slicers-pivot.xlsx（a14）与 slicers-table.xlsx（sle15）命中切片器图形框架', () => {
        const pivotWb = openNative('workbook/slicers-pivot.xlsx');
        const pivotWs = pivotWb.worksheets().find((s) => s.drawingObjects().length > 0);
        if (!pivotWs) expect.fail('缺少含切片器的工作表');
        expect(pivotWs.shapes()).toEqual([]);
        expect(
            pivotWs.drawingObjects().map((o) => {
                if (o.kind !== 'graphicFrame') expect.fail('expected slicer frame');
                return o.partModel.graphic.slicers.map((s) => s.name);
            }),
        ).toEqual([['Region'], ['Product']]);

        const tableWb = openNative('workbook/slicers-table.xlsx');
        const tableWs = tableWb.worksheets().find((s) => s.drawingObjects().length > 0);
        if (!tableWs) expect.fail('缺少含表格切片器的工作表');
        expect(tableWs.shapes()).toEqual([]);
        expect(
            tableWs.drawingObjects().map((o) => {
                if (o.kind !== 'graphicFrame') expect.fail('expected slicer frame');
                return o.partModel.graphic.slicers.map((s) => s.name);
            }),
        ).toEqual([['Product']]);
    });
});
