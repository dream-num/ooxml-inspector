import { describe, expect, it } from 'vitest';
import { deck, frame, graphicFrame, group, slide } from './slide-deck.js';

const grid = '<a:tblGrid><a:gridCol w="100"/></a:tblGrid>';
const minimal = `${grid}<a:tr h="1cm"><a:tc/></a:tr>`;

function readTable(body: string, strict = false) {
    const first = slide(graphicFrame(`<a:tbl>${body}</a:tbl>`), strict);
    const obj = deck({ first }).slideAt(0)?.objects()[0];
    if (obj?.kind !== 'graphicFrame') expect.fail('缺少图形框');
    const table = obj.table();
    if (!table) expect.fail('缺少表格');
    return table;
}

describe('图形框表格门面', () => {
    it('最小表格仅在门面补全默认值，行高保留原单位', () => {
        const table = readTable(minimal);
        expect(table).toMatchObject({ rowCount: 1, colCount: 1, tableStyleId: undefined });
        expect(table.rows()).toMatchObject([{ index: 0, height: '1cm' }]);
        const cell = table.cell(0, 0);
        if (!cell) expect.fail('缺少首格');
        expect(cell).toMatchObject({
            rowIndex: 0,
            colIndex: 0,
            gridSpan: 1,
            rowSpan: 1,
            hMerge: false,
            vMerge: false,
        });
        expect(cell.partModel).toMatchObject({
            gridSpan: undefined,
            rowSpan: undefined,
            hMerge: undefined,
            vMerge: undefined,
        });
        expect(cell.text()).toBeUndefined();
    });

    it('分别按网格和行声明计数，允许无行、无列或行内缺格', () => {
        const noRows = readTable(grid);
        expect(noRows).toMatchObject({ rowCount: 0, colCount: 1 });
        expect(noRows.rows()).toEqual([]);
        expect(noRows.cell(0, 0)).toBeUndefined();

        const noCols = readTable('<a:tblGrid/><a:tr h="0"/>');
        expect(noCols).toMatchObject({ rowCount: 1, colCount: 0 });
        expect(noCols.rows()[0]?.cells()).toEqual([]);
        expect(noCols.cell(0, 0)).toBeUndefined();
        expect(readTable(`${grid}<a:tr h="1"/>`).cell(0, 0)).toBeUndefined();
    });

    it.each([false, true])('保留合并延续格和多段落文本（strict=%s）', (strict) => {
        const table = readTable(
            `<a:tblGrid><a:gridCol w="1"/><a:gridCol w="2"/></a:tblGrid>
            <a:tr h="40">
                <a:tc gridSpan="2" rowSpan="2"><a:txBody><a:bodyPr/>
                    <a:p><a:r><a:t>A</a:t></a:r><a:br/><a:r><a:t>B</a:t></a:r></a:p>
                    <a:p><a:r><a:t>C</a:t></a:r></a:p>
                </a:txBody></a:tc>
                <a:tc hMerge="1"/>
            </a:tr>
            <a:tr h="60"><a:tc vMerge="true"/><a:tc hMerge="1" vMerge="1"/></a:tr>`,
            strict,
        );
        const rows = table.rows();
        expect(table.rows()).toBe(rows);
        expect(rows).toMatchObject([
            { index: 0, height: 40 },
            { index: 1, height: 60 },
        ]);
        for (const row of rows) {
            expect(row.partModel).toBe(table.partModel.tr[row.index]);
            const cells = row.cells();
            expect(row.cells()).toBe(cells);
            expect(cells).toHaveLength(2);
            cells.forEach((cell, colIndex) => {
                expect(cell).toMatchObject({ rowIndex: row.index, colIndex });
                expect(cell.partModel).toBe(row.partModel.tc[colIndex]);
                expect(table.cell(row.index, colIndex)).toBe(cell);
            });
        }
        expect(table.cell(0, 0)).toMatchObject({ gridSpan: 2, rowSpan: 2 });
        expect(table.cell(0, 0)?.text()).toBe('A\nB\nC');
        expect(table.cell(0, 1)).toMatchObject({ hMerge: true, vMerge: false });
        expect(table.cell(1, 0)).toMatchObject({ hMerge: false, vMerge: true });
        expect(table.cell(1, 1)).toMatchObject({ hMerge: true, vMerge: true });
    });

    it('原样保留显式负跨度', () => {
        const table = readTable(`${grid}<a:tr h="1"><a:tc gridSpan="-2" rowSpan="-3"/></a:tr>`);
        expect(table.cell(0, 0)).toMatchObject({ gridSpan: -2, rowSpan: -3 });
    });

    it('保留零跨度，非整数、负数或越界索引返回 undefined', () => {
        const table = readTable(`${grid}<a:tr h="1"><a:tc gridSpan="0" rowSpan="0"/></a:tr>`);
        expect(table.cell(0, 0)).toMatchObject({ gridSpan: 0, rowSpan: 0 });
        for (const index of [-1, 0.5, 1, Number.NaN, Number.POSITIVE_INFINITY]) {
            expect(table.cell(index, 0)).toBeUndefined();
            expect(table.cell(0, index)).toBeUndefined();
        }
    });

    it('组合内的表格按框架缓存，其他框架不解引用图表', () => {
        const nested = graphicFrame(`<a:tbl>${minimal}</a:tbl>`);
        const objects = `<p:grpSp>${group}${frame('missing')}${nested}</p:grpSp>`;
        const outer = deck({ objects }).slideAt(0)?.objects()[0];
        if (outer?.kind !== 'group') expect.fail('缺少组合');
        const [chart, obj] = outer.children();
        if (chart?.kind !== 'graphicFrame' || obj?.kind !== 'graphicFrame')
            expect.fail('缺少图形框');
        expect(chart.table()).toBeUndefined();
        const table = obj.table();
        if (!table) expect.fail('缺少嵌套表格');
        expect(obj.table()).toBe(table);
        expect(table.partModel).toBe(obj.partModel.graphic.table);
        expect(table.cell(0, 0)).toBeDefined();
    });
});
