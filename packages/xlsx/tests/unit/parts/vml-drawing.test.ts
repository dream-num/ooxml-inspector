import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS as ns, OFFICE_REL_NS as rel } from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const link = `<Relationship Id="v" Type="${rel}/vmlDrawing" Target="../custom/shapes.vml"/>`;
const ref = '<legacyDrawing r:id="v"/>';
const drawing = (body: string) =>
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">${body}</xml>`;
const control = (body: string, type = 'Drop') =>
    drawing(`<v:shape><x:ClientData ObjectType="${type}">${body}</x:ClientData></v:shape>`);

const note = (body: string) => control(body, 'Note');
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
                elementName: 'group',
                id: undefined,
                style: undefined,
                clientData: [],
                imagedata: [],
            },
            {
                elementName: 'shape',
                id: 'a',
                imagedata: [],
                style: ' left:5pt; visibility:hidden ',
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
                    { objectType: 'Checkbox', items: [{ type: 'checked', value: '1' }] },
                ],
            },
            {
                elementName: 'shape',
                imagedata: [],
                id: undefined,
                style: undefined,
                clientData: [],
            },
        ]);
        expect(part?.xmlDocument().findFirst('Checked')).toBeDefined();
        expect(part?.xmlDocument()).toBe(part?.xmlDocument());
        expect(ws.parts.legacyDrawing()).toBe(part);
    });

    it('按 XML 顺序保留重复列表项、引用、显式空值和超出安全整数范围的声明', () => {
        const ws = worksheet(
            control(`
            <x:ListItem>A &amp; B</x:ListItem><x:FmlaRange>$C$2:$C$5</x:FmlaRange>
            <x:ListItem/><x:Sel> +0002 </x:Sel><x:MultiSel>02,04</x:MultiSel>
            <x:DropStyle>custom</x:DropStyle><x:ListItem>A &amp; B</x:ListItem>
            <x:DropLines>9007199254740993</x:DropLines><x:Checked>3</x:Checked>
            <x:Locked>f</x:Locked><x:Locked/><x:Locked>True</x:Locked>
            <x:CF>custom</x:CF><x:ScriptLocation>-00</x:ScriptLocation>
            <x:FmlaMacro> Test </x:FmlaMacro><x:ScriptText><![CDATA[<test>]]></x:ScriptText>`),
        );
        expect(ws.parts.legacyDrawing()?.shapes[0]?.clientData[0]?.items).toStrictEqual([
            { type: 'listItem', value: 'A & B' },
            { type: 'fmlaRange', value: '$C$2:$C$5' },
            { type: 'listItem', value: '' },
            { type: 'sel', value: ' +0002 ' },
            { type: 'multiSel', value: '02,04' },
            { type: 'dropStyle', value: 'custom' },
            { type: 'listItem', value: 'A & B' },
            { type: 'dropLines', value: '9007199254740993' },
            { type: 'checked', value: '3' },
            { type: 'locked', value: 'f' },
            { type: 'locked', value: '' },
            { type: 'locked', value: 'True' },
            { type: 'cf', value: 'custom' },
            { type: 'scriptLocation', value: '-00' },
            { type: 'fmlaMacro', value: ' Test ' },
            { type: 'scriptText', value: '<test>' },
        ]);
    });
    it('按同一套声明读取所有对象，不把替代分支、异命名空间或未知字段提升为直接项', () => {
        const body = `<x:AutoFill>False</x:AutoFill><x:Future>1</x:Future><Row/>
            <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x"><x:Row>9</x:Row></mc:Choice></mc:AlternateContent>`;
        for (const type of ['Note', 'Movie', 'LineA', 'RectA', 'Pict']) {
            const part = worksheet(control(body, type)).parts.legacyDrawing();
            expect(part?.shapes[0]?.clientData).toEqual([
                { objectType: type, items: [{ type: 'autoFill', value: 'False' }] },
            ]);
            expect(part?.xmlDocument().root.rawStr()).toContain(body);
        }
        expect(
            worksheet(control('')).parts.legacyDrawing()?.shapes[0]?.clientData[0]?.items,
        ).toEqual([]);
    });
    it('按文档顺序保留顶层基本形状的元素名，不展开模板与分组', () => {
        const names = [
            'rect',
            'arc',
            'curve',
            'image',
            'line',
            'oval',
            'polyline',
            'roundrect',
            'shape',
        ];
        const body = names
            .map((n) => `<v:${n}><x:ClientData ObjectType="Pict"/></v:${n}>`)
            .join('');
        const part = worksheet(
            drawing(
                `<v:group><x:ClientData ObjectType="Group"><x:Locked/></x:ClientData>${body}</v:group><v:shapetype/>${body}<rect/>`,
            ),
        ).parts.legacyDrawing();
        expect(part?.shapes.map((shape) => shape.elementName)).toEqual(['group', ...names]);
        expect(part?.shapes[0]?.clientData).toEqual([
            { objectType: 'Group', items: [{ type: 'locked', value: '' }] },
        ]);
        expect(
            part?.shapes.slice(1).every((shape) => shape.clientData[0]?.objectType === 'Pict'),
        ).toBe(true);
    });
    it('逐项核对 ClientData 的 67 种子元素与公开名称', () => {
        const groups = [
            [
                'False',
                'MoveWithCells SizeWithCells Locked DefaultSize PrintObject Disabled AutoFill AutoLine AutoPict LockText JustLastX SecretEdit Default Help Cancel Dismiss Visible RowHidden ColHidden MultiLine VScroll ValidIds NoThreeD2 Colored NoThreeD FirstButton Horiz MapOCX Camera RecalcAlways AutoScale DDE UIObj',
                'moveWithCells sizeWithCells locked defaultSize printObject disabled autoFill autoLine autoPict lockText justLastX secretEdit default help cancel dismiss visible rowHidden colHidden multiLine vScroll validIds noThreeD2 colored noThreeD firstButton horiz mapOCX camera recalcAlways autoScale dde uiObj',
            ],
            [
                '-42',
                'Accel Accel2 Row Column VTEdit WidthMin Sel DropLines Checked Val Min Max Inc Page Dx',
                'accel accel2 row column vtEdit widthMin sel dropLines checked val min max inc page dx',
            ],
            ['+42', 'ScriptLanguage ScriptLocation', 'scriptLanguage scriptLocation'],
            [
                '_x0041_',
                'Anchor FmlaMacro TextHAlign TextVAlign FmlaRange SelType MultiSel LCT ListItem DropStyle FmlaLink FmlaPict FmlaGroup CF ScriptText ScriptExtended FmlaTxbx',
                'anchor fmlaMacro textHAlign textVAlign fmlaRange selType multiSel lct listItem dropStyle fmlaLink fmlaPict fmlaGroup cf scriptText scriptExtended fmlaTxbx',
            ],
        ] as const;
        const body = groups
            .flatMap(([value, names]) =>
                names.split(' ').map((name) => `<x:${name}>${value}</x:${name}>`),
            )
            .join('');
        const expected = groups.flatMap(([value, , types]) =>
            types.split(' ').map((type) => ({ type, value })),
        );
        expect(expected).toHaveLength(67);
        expect(
            worksheet(control(body)).parts.legacyDrawing()?.shapes[0]?.clientData[0]?.items,
        ).toStrictEqual(expected);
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
        control('<x:Locked>1</x:Locked>'),
        control('<x:AutoFill> true </x:AutoFill>'),
        control('<x:ScriptLanguage>-1</x:ScriptLanguage>'),
        control('<x:ScriptLocation>1.5</x:ScriptLocation>'),
        control('<x:Inc/>'),
        control('<x:Checked>&#160;1</x:Checked>'),
        control('<x:VTEdit>True</x:VTEdit>', 'Edit'),
        control('<x:Val>1e1</x:Val>'),
        control('<x:ListItem><x:Sel>2</x:Sel></x:ListItem>'),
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
