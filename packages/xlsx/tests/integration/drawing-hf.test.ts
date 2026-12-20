import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../src/common/namespace.js';
import { openWorkbook } from '../../src/index.js';

const vml = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="${OFFICE_REL_NS}">
<v:shape id="LH"><v:imagedata o:relid="rId1" o:title="red"/>
<v:imagedata id="i" src="s" o:href="h" o:althref="a" r:id="p" r:pict="q" r:href="r"/>
<imagedata/><v:imagedata o:relid="rId1"/></v:shape></xml>`;
const legacy = '<legacyDrawingHF r:id="v"/>';
const modern = '<drawingHF r:id="h" lho="7" lhf="6"/>';
const rels = (s: string) =>
    strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${s}</Relationships>`,
    );
function book(body: string, strict = false, alter = (s: string) => s, xml = vml) {
    const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const r = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const xdr = strict
        ? 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing'
        : 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const declaration = `xmlns="${ns}" xmlns:r="${r}"`;
    const sheetRels = rels(
        alter(`<Relationship Id="main" Type="${r}/drawing" Target="missing.xml"/>
    <Relationship Id="h" Type="${r}/drawing" Target="print.xml"/>${strict ? '' : `<Relationship Id="v" Type="${r}/vmlDrawing" Target="print.vml"/>`}`),
    );
    return openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`),
            '_rels/.rels': rels(`<Relationship Id="w" Type="${r}/officeDocument" Target="w.xml"/>`),
            'w.xml': strToU8(
                `<workbook ${declaration}><sheets><sheet name="S" sheetId="1" r:id="s"/><sheet name="C" sheetId="2" r:id="c"/></sheets></workbook>`,
            ),
            '_rels/w.xml.rels': rels(
                `<Relationship Id="s" Type="${r}/worksheet" Target="s.xml"/><Relationship Id="c" Type="${r}/chartsheet" Target="c.xml"/>`,
            ),
            's.xml': strToU8(`<worksheet ${declaration}><sheetData/>${body}</worksheet>`),
            'c.xml': strToU8(
                `<chartsheet ${declaration}><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="main"/>${body}</chartsheet>`,
            ),
            '_rels/s.xml.rels': sheetRels,
            '_rels/c.xml.rels': sheetRels,
            'print.vml': strToU8(xml),
            'print.xml': strToU8(`<wsDr xmlns="${xdr}"/>`),
        }),
    );
}
function parts(wb: ReturnType<typeof openWorkbook>) {
    const ws = wb.worksheetAt(0)?.parts;
    const cs = wb.chartsheetAt(0)?.parts;
    if (!ws || !cs) throw new Error('missing sheet');
    return { ws, cs };
}
it.each([false, true])('普通绘图和页眉页脚各自按需读取，跨表复用同一路径，Strict=%s', (strict) => {
    const { ws, cs } = parts(book(strict ? modern : legacy + modern, strict));
    expect(ws.worksheet.drawingHF).toMatchObject({ rId: 'h', lho: 7, lhf: 6 });
    expect(cs.chartsheet.drawingHF).toEqual(ws.worksheet.drawingHF);
    expect(cs.drawingHF()?.path).toBe('/print.xml');
    expect(ws.drawingHF()).toBe(cs.drawingHF());
    expect(ws.drawing()).toBeUndefined();
    expect(ws.legacyDrawing()).toBeUndefined();
    expect(() => cs.drawing()).toThrowError(expect.objectContaining({ code: 'INVALID_DRAWING' }));
    if (strict) expect(cs.legacyDrawingHF()).toBeUndefined();
    else {
        expect(ws.legacyDrawingHF()?.path).toBe('/print.vml');
        expect(cs.legacyDrawingHF()).toBe(ws.legacyDrawingHF());
        const shape = cs.legacyDrawingHF()?.shapes[0];
        expect(shape?.id).toBe('LH');
        expect(shape?.imagedata).toMatchObject([
            { relid: 'rId1', title: 'red', rId: undefined },
            {
                id: 'i',
                src: 's',
                href: 'h',
                althref: 'a',
                rId: 'p',
                rPict: 'q',
                rHref: 'r',
                relid: undefined,
            },
            { relid: 'rId1', title: undefined },
        ]);
    }
});
it('没有对应声明时不遍历关系表或其他绘图', () => {
    for (const p of Object.values(parts(book('')))) {
        expect(p.drawingHF()).toBeUndefined();
        expect(p.legacyDrawingHF()).toBeUndefined();
    }
});
it('访问时才报告缺失、类型不符、外部、悬空和结构错误', () => {
    for (const alter of [
        (s: string) => s.replace('Id="h"', 'Id="x"').replace('Id="v"', 'Id="y"'),
        (s: string) => s.replaceAll('/drawing"', '/image"').replace('/vmlDrawing"', '/image"'),
        (s: string) =>
            s.replaceAll(
                'Target="print.',
                'TargetMode="External" Target="https://example.org/print.',
            ),
        (s: string) => s.replaceAll('Target="print.', 'Target="absent.'),
    ]) {
        for (const p of Object.values(parts(book(legacy + modern, false, alter)))) {
            expect(p.drawingHF).toThrowError(expect.objectContaining({ code: 'INVALID_DRAWING' }));
            expect(p.legacyDrawingHF).toThrowError(
                expect.objectContaining({ code: 'INVALID_VML_DRAWING' }),
            );
        }
    }
    const { ws } = parts(book(legacy + modern, false, undefined, '<bad/>'));
    expect(ws.legacyDrawingHF).toThrowError(
        expect.objectContaining({ code: 'INVALID_VML_DRAWING', path: '/print.vml' }),
    );
    expect(ws.drawingHF()?.path).toBe('/print.xml');
});

it.each([' ', 'text', '<v:shape/>'])('只在读取 VML 时拒绝非空图片声明 %s', (text) => {
    const invalid = vml.replace(
        '<v:imagedata o:relid="rId1"/>',
        `<v:imagedata>${text}</v:imagedata>`,
    );
    const { ws } = parts(book(legacy + modern, false, undefined, invalid));
    expect(ws.drawingHF()?.path).toBe('/print.xml');
    expect(ws.legacyDrawingHF).toThrowError(
        expect.objectContaining({ code: 'INVALID_VML_DRAWING', path: '/print.vml' }),
    );
});
