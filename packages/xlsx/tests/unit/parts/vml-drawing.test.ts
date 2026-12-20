import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS as ns, OFFICE_REL_NS as rel } from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const link = `<Relationship Id="v" Type="${rel}/vmlDrawing" Target="../custom/shapes.vml"/>`;
const ref = '<legacyDrawing r:id="v"/>';
const drawing = (body: string) =>
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">${body}</xml>`;
const note = (body: string) =>
    drawing(`<v:shape><x:ClientData ObjectType="Note">${body}</x:ClientData></v:shape>`);

function worksheet(xml: string, links = link, reference = ref) {
    const rels = (items: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`,
        );
    const ws = openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="xml" ContentType="application/xml"/>
            <Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`),
            '_rels/.rels': rels(
                `<Relationship Id="wb" Type="${rel}/officeDocument" Target="xl/workbook.xml"/>`,
            ),
            'xl/workbook.xml': strToU8(
                `<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="s"/></sheets></workbook>`,
            ),
            'xl/_rels/workbook.xml.rels': rels(
                `<Relationship Id="s" Type="${rel}/worksheet" Target="sheet.xml"/>`,
            ),
            'xl/sheet.xml': strToU8(
                `<worksheet xmlns="${ns}" xmlns:r="${rel}"><sheetData/>${reference}</worksheet>`,
            ),
            'xl/_rels/sheet.xml.rels': rels(links),
            'custom/shapes.vml': strToU8(xml),
        }),
    ).worksheet('S');
    if (!ws) throw new Error('missing worksheet');
    return ws;
}

describe('工作表传统绘图', () => {
    it('只沿 legacyDrawing 显式引用加载，不从其他关系或页眉页脚推断', () => {
        for (const reference of ['', '<legacyDrawingHF r:id="v"/>']) {
            expect(worksheet('<broken>', link, reference).parts.legacyDrawing()).toBeUndefined();
        }
    });

    it('按顺序读取顶层形状和重复声明，保留整数文本、空值和原始样式', () => {
        const ws = worksheet(
            drawing(`
            <shape/><v:shapetype/><v:group><v:shape/></v:group>
            <v:shape id="a" style=" left:5pt; visibility:hidden ">
             <x:ClientData ObjectType="Note">
                <x:Row> +001 </x:Row><Column/><x:Column>9007199254740993</x:Column>
                <x:Visible/><x:Visible>False</x:Visible><x:Anchor> 1,2 </x:Anchor>
                <x:Row>0</x:Row><x:Anchor/>
             </x:ClientData>
             <x:ClientData ObjectType="Checkbox"><x:Checked>1</x:Checked></x:ClientData>
            </v:shape><v:shape/>`),
        );
        const part = ws.parts.legacyDrawing();
        expect(part?.path).toBe('/custom/shapes.vml');
        expect(part?.shapes).toStrictEqual([
            {
                id: 'a',
                style: ' left:5pt; visibility:hidden ',
                imagedata: [],
                clientData: [
                    {
                        objectType: 'Note',
                        items: [
                            { type: 'row', value: ' +001 ' },
                            { type: 'column', value: '9007199254740993' },
                            { type: 'visible', value: '' },
                            { type: 'visible', value: 'False' },
                            { type: 'anchor', value: ' 1,2 ' },
                            { type: 'row', value: '0' },
                            { type: 'anchor', value: '' },
                        ],
                    },
                    { objectType: 'Checkbox' },
                ],
            },
            { id: undefined, style: undefined, clientData: [], imagedata: [] },
        ]);
        expect(part?.xmlDocument().findFirst('Checked')).toBeDefined();
        expect(part?.xmlDocument()).toBe(part?.xmlDocument());
        expect(ws.parts.legacyDrawing()).toBe(part);
    });

    it('不补锚点、位置和可见性', () => {
        expect(worksheet(note('')).parts.legacyDrawing()?.shapes[0]?.clientData).toEqual([
            { objectType: 'Note', items: [] },
        ]);
    });

    it.each([
        ['', '/xl/sheet.xml'],
        [link.replace('vmlDrawing', 'drawing'), '/xl/sheet.xml'],
        [link.replace('Target=', 'TargetMode="External" Target='), '/xl/sheet.xml'],
        [link.replace('shapes.vml', 'missing.vml'), '/custom/missing.vml'],
    ])('访问时报告无效关系或缺失目标 %#', (links, path) => {
        const ws = worksheet('<xml/>', links);
        expect(ws.parts.worksheet.legacyDrawing?.rId).toBe('v');
        expect(() => ws.parts.legacyDrawing()).toThrowError(
            expect.objectContaining({ code: 'INVALID_VML_DRAWING', path }),
        );
    });

    it.each([
        '<root/>',
        '<xml xmlns="urn:foreign"/>',
        drawing('<v:shape><x:ClientData/></v:shape>'),
        drawing('<v:shape><x:ClientData ObjectType="note"/></v:shape>'),
        note('<x:Row>1.2</x:Row>'),
        note('<x:Column/>'),
        note('<x:Visible>1</x:Visible>'),
        note('<x:Anchor><x:Row/></x:Anchor>'),
    ])('访问时报告声明损坏，不缓存失败结果 %#', (xml) => {
        const ws = worksheet(xml);
        expect(ws.parts.comments()).toBeUndefined();
        for (let i = 0; i < 2; i++) {
            expect(() => ws.parts.legacyDrawing()).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_VML_DRAWING',
                    path: '/custom/shapes.vml',
                }),
            );
        }
    });
    it('保留底层 XML 错误', () => {
        const ws = worksheet('<xml><unbound:shape/></xml>');
        expect(() => ws.parts.legacyDrawing()).toThrow(XmlError);
    });
});
