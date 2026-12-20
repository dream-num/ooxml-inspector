import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { drawingTextBodyToPlainText, openWorkbook } from '../../src/index.js';

const original = readFileSync(
    new URL('../fixtures/excel-native/drawing/chart-sheet.xlsx', import.meta.url),
);
const base = 'http://schemas.openxmlformats.org/drawingml/2006';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function withDrawing() {
    const files = unzipSync(original);
    const chart = files['xl/charts/chart1.xml'];
    const types = files['[Content_Types].xml'];
    if (!chart || !types) throw new Error('Missing chart or content types');
    files['xl/charts/chart1.xml'] = strToU8(
        strFromU8(chart).replace('</c:chartSpace>', '<c:userShapes r:id="rId1"/></c:chartSpace>'),
    );
    files['xl/charts/_rels/chart1.xml.rels'] = strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/chartUserShapes" Target="../drawings/drawing2.xml"/></Relationships>`,
    );
    files['[Content_Types].xml'] = strToU8(
        strFromU8(types).replace(
            '</Types>',
            '<Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/></Types>',
        ),
    );
    files['xl/drawings/drawing2.xml'] =
        strToU8(`<c:userShapes xmlns:c="${base}/chart" xmlns:d="${base}/chartDrawing" xmlns:a="${base}/main">
        <d:relSizeAnchor>
            <d:from><d:x>0.1</d:x><d:y>0.1</d:y></d:from><d:to><d:x>0.4</d:x><d:y>0.2</d:y></d:to>
            <d:sp>
                <d:nvSpPr><d:cNvPr id="2" name="Note"/><d:cNvSpPr txBox="1"/></d:nvSpPr>
                <d:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></d:spPr>
                <d:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Review total</a:t></a:r></a:p></d:txBody>
            </d:sp>
        </d:relSizeAnchor>
    </c:userShapes>`);
    return zipSync(files);
}

it('图表工作表的文字框归图表绘图所有，不加入页签顶层对象', () => {
    for (const bytes of [original, withDrawing()]) {
        const wb = openWorkbook(bytes);
        const sheet = wb.chartsheet('ChartTab');
        const frame = sheet?.drawingObjects()[0];
        if (!sheet || frame?.kind !== 'graphicFrame') expect.fail('缺少图表工作表或图表框架');
        const chart = frame.chart();
        if (!chart) expect.fail('缺少普通图表');
        expect(chart).toBe(sheet.parts.charts()[0]);
        const drawing = wb.parts.chartDrawing(chart);
        if (bytes === original) expect(drawing).toBeUndefined();
        else {
            expect(drawing?.path).toBe('/xl/drawings/drawing2.xml');
            expect(drawing?.anchors).toHaveLength(1);
            const anchor = drawing?.anchors[0];
            if (
                anchor?.type !== 'relSizeAnchor' ||
                anchor.object.type !== 'sp' ||
                !anchor.object.txBody
            )
                expect.fail('缺少图表内的文字框');
            expect(anchor.from).toEqual({ x: 0.1, y: 0.1 });
            expect(anchor.to).toEqual({ x: 0.4, y: 0.2 });
            expect(anchor.object.cNvSpPr.txBox).toBe(true);
            expect(anchor.object.cNvPr).toMatchObject({ id: 2, name: 'Note' });
            expect(drawingTextBodyToPlainText(anchor.object.txBody)).toBe('Review total');
        }
        expect(sheet.shapes()).toHaveLength(0);
        expect(sheet.drawingObjects().map((o) => o.kind)).toEqual(['graphicFrame']);
    }
});
