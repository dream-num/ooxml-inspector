import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import { DrawingMlError } from '../src/errors.js';
import { readDrawingTable } from '../src/main/table.js';
import { drawingTextBodyToPlainText } from '../src/main/text-body.js';

const grid = '<tblGrid><gridCol w="123"/><gridCol w="1cm"/></tblGrid>';
function parse(body: string, ns = DRAWINGML_MAIN_NS) {
    return readXml(`<tbl xmlns="${ns}">${body}</tbl>`, (r) => {
        r.readRoot();
        return readDrawingTable(r, ns, 'INVALID_DRAWING', '/slide.xml');
    });
}
describe('DrawingML 表格', () => {
    it('网格必填但允许没有列或行，省略属性不补值', () => {
        expect(parse('<tblGrid/>')).toStrictEqual({ tblPr: undefined, tblGrid: [], tr: [] });
        const item = parse(
            `${grid}<tr h="0"><tc/><tc gridSpan="1" vMerge="false"><tcPr/></tc></tr>`,
        );
        expect(item.tr[0]?.tc).toMatchObject([
            { gridSpan: undefined, vMerge: undefined, tcPr: undefined },
            { gridSpan: 1, vMerge: false, tcPr: { marL: undefined, anchor: undefined } },
        ]);
    });
    it('保留 PowerPoint 重存时会移除的重复标识和零跨度', () => {
        const table = parse(`${grid}<tr h="40"><tc id="same" gridSpan="0"/><tc id="same"/></tr>`);
        expect(table.tr[0]?.tc).toMatchObject([{ id: 'same', gridSpan: 0 }, { id: 'same' }]);
    });
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '保留合并声明、文本与直接格式 %s',
        (ns) => {
            const alpha = ns === DRAWINGML_MAIN_NS ? '75000' : '75%';
            const ext = '<extLst><ext uri="custom"><v xmlns="urn:test"/></ext></extLst>';
            const table = parse(
                `<tblPr firstRow="0" bandCol="1"><noFill/><effectLst/>${ext}</tblPr>${grid}
 <tr h="40"><tc id="header" gridSpan="2" rowSpan="2">
 <txBody><bodyPr/><p><r><rPr><solidFill><srgbClr val="0055AA"><alpha val="${alpha}"/></srgbClr></solidFill></rPr><t>Revenue</t></r></p></txBody>
 <tcPr anchor="ctr" marL="20000" marB="2mm" vert="vert270" anchorCtr="1" horzOverflow="clip">
 <lnL w="12700"/><lnR/><lnT/><lnB/><lnTlToBr/><lnBlToTr/>
 <solidFill><srgbClr val="FFCCAA"/></solidFill><headers/>${ext}</tcPr>${ext}</tc><tc hMerge="1"/></tr>
 <tr h="60"><tc vMerge="true"/><tc hMerge="1" vMerge="1"><tcPr><headers><header>header</header></headers></tcPr></tc></tr>`,
                ns,
            );
            expect(table.tblPr).toMatchObject({
                firstRow: false,
                bandCol: true,
                fill: { type: 'noFill' },
                extLst: [{ uri: 'custom' }],
            });
            expect(table.tblGrid.map((col) => col.w)).toEqual([123, '1cm']);
            expect(table.tr[1]?.tc).toMatchObject([
                { vMerge: true },
                { hMerge: true, vMerge: true, tcPr: { headers: ['header'] } },
            ]);
            const cell = table.tr[0]?.tc[0];
            if (!cell?.txBody) expect.fail('缺少表格文本');
            expect(cell).toMatchObject({
                id: 'header',
                gridSpan: 2,
                rowSpan: 2,
                tcPr: {
                    anchor: 'ctr',
                    marL: 20000,
                    marB: '2mm',
                    vert: 'vert270',
                    anchorCtr: true,
                    horzOverflow: 'clip',
                    lnL: { w: 12700 },
                    lnBlToTr: {},
                    fill: { color: { val: 'FFCCAA' } },
                    headers: [],
                    extLst: [{ uri: 'custom' }],
                },
            });
            expect(cell.extLst[0]?.node.children()[0]?.namespace).toBe('urn:test');
            expect(drawingTextBodyToPlainText(cell.txBody)).toBe('Revenue');
            expect(cell.txBody.paragraphs[0]?.runs[0]?.rPr?.fill).toMatchObject({
                color: { val: '0055AA', transforms: [{ type: 'alpha', val: 75000 }] },
            });
        },
    );
    it.each([
        '',
        '<tblGrid/><tblGrid/>',
        '<tblGrid><gridCol/></tblGrid>',
        `${grid}<tblPr/>`,
        `${grid}<tr/>`,
        `<tblPr firstCol="yes"/>${grid}`,
        `<tblPr><noFill/><grpFill/></tblPr>${grid}`,
        `<tblPr><tableStyleId>bad</tableStyleId></tblPr>${grid}`,
        `<tblPr><tableStyle/><tableStyleId/></tblPr>${grid}`,
        ...[
            '<tc rowSpan="2147483648"/>',
            '<tc hMerge="2"/>',
            '<tc><tcPr/><txBody/></tc>',
            '<tc><tcPr anchor="middle"/></tc>',
            '<tc><tcPr marR="2147483648"/></tc>',
            '<tc><tcPr><lnB/><lnT/></tcPr></tc>',
            '<tc><tcPr><solidFill/><noFill/></tcPr></tc>',
            '<tc><tcPr><headers><header><x/></header></headers></tcPr></tc>',
        ].map((content) => `${grid}<tr h="1">${content}</tr>`),
    ])('拒绝非法声明 %s', (body) => {
        expect(() => parse(body)).toThrow(DrawingMlError);
    });
});

describe('表格行列标识扩展', () => {
    const col = '{9D8B030D-6E8A-4147-A177-3AD203B41FA5}';
    const row = '{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}';
    function ext(uri: string, xml: string) {
        return `<ext uri="${uri}" xmlns:x="http://schemas.microsoft.com/office/drawing/2014/main">${xml}</ext>`;
    }
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '按宿主和 URI 分派，保留重复值与未知扩展顺序 %s',
        (ns) => {
            const column = ext(col.toLowerCase(), '<x:colId val="4294967295"/>');
            const identifier = ext(row, '<x:rowId val="0"/>');
            const tr = `<tr h="2"><extLst>${identifier}</extLst></tr>`;
            const table = parse(
                `<tblGrid><gridCol w="1"><extLst>${identifier}${column}</extLst></gridCol></tblGrid>${tr}${tr}`,
                ns,
            );
            expect(table.tblGrid[0]?.extLst).toMatchObject([
                { type: 'unknown', uri: row },
                { type: 'colId', uri: col.toLowerCase(), val: 4294967295 },
            ]);
            expect(table.tr.map((item) => item.extLst)).toStrictEqual([
                [{ type: 'rowId', uri: row, val: 0 }],
                [{ type: 'rowId', uri: row, val: 0 }],
            ]);
        },
    );
    it.each([
        '',
        '<x:rowId/>',
        '<x:rowId val="-1"/>',
        '<x:rowId val="4294967296"/>',
        '<rowId val="1"/>',
        '<x:colId val="1"/>',
        '<x:rowId val="0"/><x:rowId val="1"/>',
        '<x:rowId val="1"><x:bad/></x:rowId>',
    ])('拒绝错误的行标识载荷 %s', (xml) => {
        expect(() => parse(`${grid}<tr h="2"><extLst>${ext(row, xml)}</extLst></tr>`)).toThrow(
            DrawingMlError,
        );
    });
});
