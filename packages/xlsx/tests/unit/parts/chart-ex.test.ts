import { DRAWINGML_MAIN_STRICT_NS, DRAWINGML_CHART_EX_NS as cx } from '@ooxml-inspector/drawingml';
import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    SPREADSHEET_STRICT_NS as ns,
    OFFICE_REL_STRICT_NS as rel,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const type = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
const target = 'Target="assets/a.xml"';
function workbook(relationship = `Type="${type}" ${target}`, xml?: string) {
    const rels = (body: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
        );
    const drawingRef = rels(`<Relationship Id="d" Type="${rel}/drawing" Target="draw.xml"/>`);
    const frame = (
        id: string,
    ) => `<graphicFrame><nvGraphicFramePr><cNvPr id="1" name="chart"/><cNvGraphicFramePr/></nvGraphicFramePr><xfrm/>
    <a:graphic><a:graphicData uri="${cx}"><cx:chart r:id="${id}"/></a:graphicData></a:graphic></graphicFrame>`;
    const part = strToU8(
        xml ??
            `<chartSpace xmlns="${cx}"><chartData><data id="1"><numDim type="val"><f>x</f></numDim></data></chartData><chart><plotArea><plotAreaRegion/></plotArea></chart></chartSpace>`,
    );
    return openWorkbook(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/assets/a.xml" ContentType="application/vnd.ms-office.chartex+xml"/><Override PartName="/assets/b.xml" ContentType="application/vnd.ms-office.chartex+xml"/></Types>',
            ),
            '_rels/.rels': rels(
                `<Relationship Id="w" Type="${rel}/officeDocument" Target="book.xml"/>`,
            ),
            'book.xml': strToU8(
                `<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="s"/><sheet name="C" sheetId="2" r:id="c"/></sheets></workbook>`,
            ),
            '_rels/book.xml.rels': rels(
                `<Relationship Id="s" Type="${rel}/worksheet" Target="s.xml"/><Relationship Id="c" Type="${rel}/chartsheet" Target="c.xml"/>`,
            ),
            's.xml': strToU8(
                `<worksheet xmlns="${ns}" xmlns:r="${rel}"><sheetData/><drawing r:id="d"/></worksheet>`,
            ),
            'c.xml': strToU8(
                `<chartsheet xmlns="${ns}" xmlns:r="${rel}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="d"/></chartsheet>`,
            ),
            '_rels/s.xml.rels': drawingRef,
            '_rels/c.xml.rels': drawingRef,
            'draw.xml':
                strToU8(`<wsDr xmlns="http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:cx="${cx}" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <absoluteAnchor><pos x="0" y="0"/><ext cx="1" cy="1"/><m:AlternateContent><m:Choice Requires="cx">${frame('a')}</m:Choice><m:Choice Requires="cx">${frame('b')}</m:Choice><m:Fallback>${frame('a')}</m:Fallback></m:AlternateContent><clientData/></absoluteAnchor></wsDr>`),
            '_rels/draw.xml.rels': rels(
                `<Relationship Id="b" Type="${type}" Target="assets/b.xml"/>${relationship ? `<Relationship Id="a" ${relationship}/>` : ''}`,
            ),
            'assets/a.xml': part,
            'assets/b.xml': part,
        }),
    );
}
it('按绘图分支顺序保留重复引用，工作表和图表工作表共享路径缓存', () => {
    const wb = workbook();
    const ws = wb.worksheetAt(0)?.parts;
    const cs = wb.chartsheetAt(0)?.parts;
    const charts = cs?.chartExs();
    expect(charts?.map((c) => c.path)).toEqual(['/assets/a.xml', '/assets/b.xml', '/assets/a.xml']);
    expect(cs?.chartExs()).toBe(charts);
    expect(charts?.[0]).toBe(charts?.[2]);
    expect(ws?.chartExs()[1]).toBe(charts?.[1]);
    expect(cs?.charts()).toEqual([]);
});
it.each([
    ['', '/draw.xml'],
    [`Type="${rel}/chart" ${target}`, '/draw.xml'],
    [`Type="${type.toLowerCase()}" ${target}`, '/draw.xml'],
    [`Type="${type}" Target="https://example.org/file" TargetMode="External"`, '/draw.xml'],
    [`Type="${type}" Target="gone.xml"`, '/gone.xml'],
])('缺失或错误关系仅在请求扩展图表时报错 %#', (relationship, path) => {
    const parts = workbook(relationship).worksheetAt(0)?.parts;
    expect(parts?.charts()).toEqual([]);
    expect(() => parts?.chartExs()).toThrowError(
        expect.objectContaining({ code: 'INVALID_CHART', path }),
    );
});
it('损坏的扩展图表延迟到读取时才报错，不会缓存为成功', () => {
    const parts = workbook(undefined, '<bad/>').chartsheetAt(0)?.parts;
    expect(parts?.charts()).toEqual([]);
    for (let i = 0; i < 2; i++)
        expect(() => parts?.chartExs()).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/assets/a.xml' }),
        );
});
