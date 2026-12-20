import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

const ns = 'http://schemas.microsoft.com/office/drawing/2012/timeslicer';
function drawing(payload: string, requires = 'tsle') {
    const files = unzipSync(
        readFileSync(
            new URL('../fixtures/excel-native/workbook/slicers-table.xlsx', import.meta.url),
        ),
    );
    const path = 'xl/drawings/drawing1.xml';
    const source = files[path];
    if (!source) expect.fail('缺少绘图样张');
    const xml = strFromU8(source);
    files[path] = strToU8(
        xml
            .replace(
                'Requires="sle15"',
                `Requires="${requires}" xmlns:tsle="${ns}" xmlns:f="urn:future"`,
            )
            .replace(/<sle:slicer [^>]+\/>/, payload)
            .replace('http://schemas.microsoft.com/office/drawing/2010/slicer', ns),
    );
    return openWorkbook(zipSync(files))
        .worksheets()
        .find((ws) => ws.parts.worksheet.drawing);
}

it('在切片器样张副本中核对时间线图框，保留替代分支并按 Requires 选择', () => {
    const payload =
        '<tsle:timeslicer name="Date"><tsle:extLst><a:ext uri="u"><f:item/></a:ext></tsle:extLst></tsle:timeslicer><tsle:timeslicer name="D2"/>';
    const ws = drawing(payload);
    const obj = ws?.drawingObjects()[0];
    if (obj?.kind !== 'graphicFrame') expect.fail('未选中时间线图框');
    expect(obj.partModel.graphic.timeSlicers).toMatchObject([
        { name: 'Date', extLst: [{ type: 'unknown', uri: 'u' }] },
        { name: 'D2', extLst: [] },
    ]);
    expect(obj.partModel.graphic.slicers).toEqual([]);
    const fallback = drawing(payload, 'tsle f');
    expect(fallback?.drawingObjects()[0]?.kind).toBe('shape');
    const anchor = fallback?.parts.drawing()?.anchors[0];
    if (!anchor || anchor.type === 'alternateContent') expect.fail('缺少直接锚点');
    expect(anchor.object).toMatchObject({
        type: 'alternateContent',
        choices: [{ requiresNamespaces: [ns, 'urn:future'] }],
    });
});
it.each([
    '<tsle:timeslicer/>',
    '<tsle:timeslicer name="A"><tsle:extLst/><tsle:extLst/></tsle:timeslicer>',
    '<tsle:timeslicer name="A"><tsle:extLst><a:ext/></tsle:extLst></tsle:timeslicer>',
])('未命中分支也校验时间线图框 %#', (payload) => {
    expect(() => drawing(payload, 'f')?.parts.drawing()).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING' }),
    );
});
