import { describe, expect, it } from 'vitest';
import { readBlockContainer } from '../../src/parts/shared/block.js';
import { readTable } from '../../src/parts/shared/table.js';
import { strictWord, word } from '../package.js';
import { hostError, readShared } from './shared.js';

function table(children: string, ns = word) {
    return readShared('tbl', children, (r, host) => readTable(r, host), ns);
}
function cell(props: string) {
    return `<w:tc><w:tcPr>${props}</w:tcPr><w:p/></w:tc>`;
}

describe('共享表格', () => {
    it('区分省略和空属性、空网格、空行', () => {
        expect(() => table('')).toThrowError(hostError);
        expect(() => table('<w:tblGrid/>')).toThrowError(hostError);
        const min = table('<w:tblPr/>');
        expect(min.tblGrid).toBeUndefined();
        expect(min.rows).toStrictEqual([]);
        const t = table('<w:tblPr/><w:tblGrid/><w:tr/><w:tr><w:trPr/><w:tc><w:p/></w:tc></w:tr>');
        expect(t.tblPr).toMatchObject({
            tblStyle: undefined,
            tblW: undefined,
            tblBorders: undefined,
        });
        expect(t.tblGrid).toStrictEqual({ columns: [] });
        expect(t.rows).toStrictEqual([
            { trPr: undefined, cells: [] },
            {
                trPr: { trHeight: undefined, tblHeader: undefined, cantSplit: undefined },
                cells: [
                    {
                        tcPr: undefined,
                        blocks: [{ type: 'paragraph', paragraph: { pPr: undefined, content: [] } }],
                    },
                ],
            },
        ]);
    });
    it('Transitional 保留物理边、样式位掩码与表格、行、单元格属性', () => {
        const t = table(`<w:bookmarkStart/><w:tblPr>
            <w:tblStyle w:val="Grid"/><w:tblW w:w=" 2500 " w:type="pct"/><w:jc w:val="right"/><w:tblInd w:type="dxa" w:w="-120"/>
            <w:tblBorders><w:top w:val="single" w:color="FEab00" w:sz="8" w:space="1"/><w:start w:val="dotted"/><w:left w:val="nil"/><w:right w:val="none"/><w:insideH w:val="double"/><w:insideV w:val="dashed"/></w:tblBorders>
            <w:shd w:val="clear" w:fill="auto"/><w:tblLayout w:type="autofit"/>
            <w:tblCellMar><w:left w:w="10"/><w:right w:w="20"/></w:tblCellMar>
            <w:tblLook w:val=" 04a0 " w:firstRow="on" w:lastRow="0" w:firstColumn="true" w:lastColumn="false" w:noHBand="off" w:noVBand="1"/>
        </w:tblPr><w:tblGrid><w:gridCol/><w:gridCol w:w="2400"/><w:gridCol w:w="1cm"/><w:tblGridChange w:id="0"><w:tblGrid/></w:tblGridChange></w:tblGrid>
        <w:tr><w:tblPrEx/><w:trPr><w:tblHeader/><w:trHeight w:val="300" w:hRule="atLeast"/><w:cantSplit w:val="off"/><w:ins w:id="1"/><w:del w:id="2"/><w:trPrChange w:id="3"><w:trPr/></w:trPrChange></w:trPr>
        ${cell(`<w:tcW w:w="0" w:type="auto"/><w:gridSpan w:val="2"/><w:hMerge/><w:vMerge w:val="restart"/>
           <w:tcBorders><w:left w:val="dotted"/><w:tl2br w:val="double"/><w:tr2bl w:val="single"/></w:tcBorders>
           <w:shd w:val="solid" w:themeFill="accent2"/><w:noWrap/><w:tcMar><w:right w:w="30" w:type="dxa"/></w:tcMar>
           <w:textDirection w:val="tbRl"/><w:vAlign w:val="bottom"/>`)}</w:tr><w:bookmarkEnd/>`);
        expect(t.tblPr).toMatchObject({
            tblStyle: 'Grid',
            tblW: { w: 2500, type: 'pct' },
            jc: 'right',
            tblInd: { type: 'dxa', w: -120 },
            tblBorders: {
                top: { val: 'single', color: 'FEab00', sz: 8, space: 1 },
                start: { val: 'dotted' },
                left: { val: 'nil' },
                right: { val: 'none' },
                insideH: { val: 'double' },
                insideV: { val: 'dashed' },
            },
            shd: { val: 'clear', fill: 'auto' },
            tblLayout: { type: 'autofit' },
            tblCellMar: { left: { w: 10 }, right: { w: 20 } },
            tblLook: {
                val: '04a0',
                firstRow: true,
                lastRow: false,
                firstColumn: true,
                lastColumn: false,
                noHBand: false,
                noVBand: true,
            },
        });
        expect(t.tblGrid?.columns).toStrictEqual([{ w: undefined }, { w: 2400 }, { w: '1cm' }]);
        expect(t.rows[0]?.trPr).toStrictEqual({
            tblHeader: true,
            trHeight: { val: 300, hRule: 'atLeast' },
            cantSplit: false,
            ins: { id: '1' },
            del: { id: '2' },
            trPrChange: {
                id: '3',
                trPr: { trHeight: undefined, tblHeader: undefined, cantSplit: undefined },
            },
        });
        expect(t.rows[0]?.cells[0]?.tcPr).toMatchObject({
            tcW: { w: 0, type: 'auto' },
            gridSpan: 2,
            vMerge: { val: 'restart' },
            tcBorders: {
                left: { val: 'dotted' },
                tl2br: { val: 'double' },
                tr2bl: { val: 'single' },
            },
            shd: { val: 'solid', themeFill: 'accent2' },
            noWrap: true,
            tcMar: { right: { w: 30, type: 'dxa' } },
            textDirection: 'tbRl',
            vAlign: 'bottom',
        });
    });
    it('Strict 使用逻辑边，表格宽度保留百分号与长度单位，网格宽度可用整数', () => {
        const t = table(
            `<w:tblPr><w:tblW w:type="pct" w:w="50.25%"/><w:jc w:val="start"/><w:tblInd w:w="-1cm"/>
        <w:tblBorders><w:end w:val="wave"/></w:tblBorders><w:tblLayout w:type="fixed"/>
        <w:tblCellMar><w:start w:w="0.50pt"/><w:end w:w="2pt"/></w:tblCellMar><w:tblLook w:firstRow="true"/></w:tblPr>
        <w:tblGrid><w:gridCol w:w="160"/></w:tblGrid><w:tr>${cell('<w:tcW w:type="auto" w:w="0pt"/><w:tcBorders><w:start w:val="double"/></w:tcBorders><w:tcMar><w:end w:w="0pt"/></w:tcMar><w:textDirection w:val="rlV"/>')}</w:tr>`,
            strictWord,
        );
        expect(t.tblPr).toMatchObject({
            tblW: { type: 'pct', w: '50.25%' },
            jc: 'start',
            tblInd: { w: '-1cm' },
            tblBorders: { end: { val: 'wave' } },
            tblLayout: { type: 'fixed' },
            tblCellMar: { start: { w: '0.50pt' }, end: { w: '2pt' } },
            tblLook: { firstRow: true, val: undefined },
        });
        expect(t.tblGrid?.columns).toEqual([{ w: 160 }]);
        expect(t.rows[0]?.cells[0]?.tcPr).toMatchObject({
            tcW: { type: 'auto', w: '0pt' },
            tcBorders: { start: { val: 'double' } },
            tcMar: { end: { w: '0pt' } },
            textDirection: 'rlV',
        });
    });
    it.each([word, strictWord])('不计算合并，保留 gridSpan 和 vMerge 四态 %s', (ns) => {
        const t = table(
            `<w:tblPr/><w:tr>${cell('<w:gridSpan w:val="0"/>')}${cell('<w:gridSpan w:val="-1"/><w:vMerge/>')}${cell('<w:gridSpan w:val="9007199254740993"/><w:vMerge w:val="restart"/>')}${cell('<w:vMerge w:val="continue"/>')}</w:tr>`,
            ns,
        );
        const cells = t.rows[0]?.cells;
        expect(cells?.map((c) => c.tcPr?.gridSpan)).toStrictEqual([
            0,
            -1,
            '9007199254740993',
            undefined,
        ]);
        expect(cells?.map((c) => c.tcPr?.vMerge)).toStrictEqual([
            undefined,
            { val: undefined },
            { val: 'restart' },
            { val: 'continue' },
        ]);
    });
    it('保留控件并跳过兼容分支，不提升后代，不误报空格', () => {
        const t =
            table(`<w:tblPr/><w:sdt><w:sdtContent><w:tr/></w:sdtContent></w:sdt><w:tr><w:customXml><w:tc/></w:customXml>
        <w:tc><w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt></w:tc><w:tc><w:altChunk/></w:tc>
        <w:tc><mc:AlternateContent><mc:Fallback><w:p/></mc:Fallback></mc:AlternateContent></w:tc>
        <w:tc><w:p/><w:tbl><w:tblPr/></w:tbl></w:tc><w:tc><w:tbl><w:tblPr/></w:tbl></w:tc></w:tr>`);
        expect(t.rows).toHaveLength(1);
        expect(t.rows[0]?.cells.map((c) => c.blocks.map((b) => b.type))).toEqual([
            ['sdt'],
            [],
            [],
            ['paragraph', 'table'],
            ['table'],
        ]);
    });
    it.each(['hdr', 'ftr'] as const)('共享块读取器在 %s 不接受正文末节', (parent) => {
        const parse = (xml: string) =>
            readShared(parent, xml, (r, h) => readBlockContainer(r, h, parent));
        expect(parse('<w:tbl><w:tblPr/></w:tbl><w:p/>').blocks.map((b) => b.type)).toEqual([
            'table',
            'paragraph',
        ]);
        expect(() => parse('<w:sectPr/>')).toThrowError(hostError);
    });
    it('逐路径限制嵌套深度，超限使用当前宿主错误', () => {
        const nest = (n: number) =>
            `<w:tblPr/>${'<w:tr><w:tc><w:tbl><w:tblPr/>'.repeat(n)}${'</w:tbl></w:tc></w:tr>'.repeat(n)}`;
        expect(
            table(
                `<w:tblPr/>${'<w:tr><w:tc><w:tbl><w:tblPr/>'.repeat(31)}${'</w:tbl></w:tc></w:tr>'.repeat(31)}`.repeat(
                    1,
                ),
            ).rows,
        ).toHaveLength(1);
        const branch = `${'<w:tr><w:tc><w:tbl><w:tblPr/>'.repeat(31)}${'</w:tbl></w:tc></w:tr>'.repeat(31)}`;
        expect(table(`<w:tblPr/>${branch}${branch}`).rows).toHaveLength(2);
        expect(() => table(nest(32))).toThrowError(hostError);
    });
    it.each([
        '<w:tblPr/><w:tblPr/>',
        '<w:tblGrid/><w:tblGrid/>',
        '<w:tblGrid/><w:tblPr/>',
        '<w:tr/><w:tblGrid/>',
        '<w:sdt/><w:tblPr/>',
        '<w:tblPr/><w:bookmarkStart/><w:tblGrid/>',
        '<w:p/>',
        '<w:tblGrid><w:tblGridChange w:id="1"><w:tblGrid/></w:tblGridChange><w:gridCol/></w:tblGrid>',
        '<w:tblGrid><w:gridCol w:w="-1"/></w:tblGrid>',
        '<w:tr><w:tblPrEx/><w:tblPrEx/></w:tr>',
        '<w:tr><w:trPr/><w:tblPrEx/></w:tr>',
        '<w:tr><w:trPr/><w:trPr/></w:tr>',
        '<w:tr><w:sdt/><w:trPr/></w:tr>',
        '<w:tr><w:tc><w:p/></w:tc><w:trPr/></w:tr>',
        '<w:tr><w:p/></w:tr>',
        '<w:tr><w:tc/></w:tr>',
        '<w:tr><w:tc><w:tcPr/></w:tc></w:tr>',
        '<w:tr><w:tc><x:AlternateContent/></w:tc></w:tr>',
        '<w:tr><w:tc><w:tcPr/><w:tcPr/><w:p/></w:tc></w:tr>',
        '<w:tr><w:tc><w:p/><w:tcPr/></w:tc></w:tr>',
        '<w:tr><w:tc><w:sdt/><w:tcPr/></w:tc></w:tr>',
        '<w:tr><w:tc><w:sectPr/></w:tc></w:tr>',
    ])('拒绝结构或顺序错误 %s', (xml) => expect(() => table(xml)).toThrowError(hostError));
    it.each([
        '<w:tblW w:type="px"/>',
        '<w:tblW w:w=" 50%"/>',
        '<w:tblW w:w="1cm "/>',
        '<w:tblW w:w="&#160;4"/>',
        '<w:tblStyle/>',
        '<w:tblLook w:val="A"/>',
        '<w:tblLayout w:type="auto"/>',
        '<w:tblBorders><w:start/></w:tblBorders>',
        '<w:tblCellMar><w:end/><w:top/></w:tblCellMar>',
        '<w:tblLook/><w:tblW/>',
        '<w:shd w:val="clear"/><w:shd w:val="solid"/>',
    ])('拒绝非法表属性 %s', (xml) =>
        expect(() => table(`<w:tblPr>${xml}</w:tblPr>`)).toThrowError(hostError),
    );
    it.each([
        '<w:trHeight w:val="-1"/>',
        '<w:trHeight w:hRule="fixed"/>',
        '<w:tblHeader w:val="0"/><w:tblHeader/>',
        '<w:del w:id="1"/><w:ins w:id="2"/>',
        '<w:ins w:id="1"/><w:cantSplit/>',
    ])('拒绝非法行属性 %s', (xml) =>
        expect(() => table(`<w:tblPr/><w:tr><w:trPr>${xml}</w:trPr></w:tr>`)).toThrowError(
            hostError,
        ),
    );
    it.each([
        '<w:gridSpan/>',
        '<w:gridSpan w:val="1.5"/>',
        '<w:vMerge w:val=" continue"/>',
        '<w:vMerge/><w:vMerge/>',
        '<w:vMerge/><w:gridSpan w:val="2"/>',
        '<w:tcBorders><w:top w:val="bad"/></w:tcBorders>',
        '<w:vAlign w:val="middle"/>',
        '<w:noWrap w:val=""/>',
        '<w:cellIns w:id="1"/><w:cellMerge w:id="2"/>',
    ])('拒绝非法单元格属性 %s', (xml) =>
        expect(() => table(`<w:tr>${cell(xml)}</w:tr>`)).toThrowError(hostError),
    );
    it.each([
        '<w:jc w:val="left"/>',
        '<w:tblW w:w="2500" w:type="pct"/>',
        '<w:tblLook w:val="0000"/>',
        '<w:tblLook w:firstRow="on"/>',
        '<w:tblBorders><w:right w:val="none"/></w:tblBorders>',
        '<w:tblCellMar><w:left/></w:tblCellMar>',
    ])('Strict 拒绝 Transitional 表属性 %s', (xml) =>
        expect(() => table(`<w:tblPr>${xml}</w:tblPr>`, strictWord)).toThrowError(hostError),
    );
    it.each([
        '<w:hMerge/>',
        '<w:textDirection w:val="tbRl"/>',
        '<w:tcMar><w:right/></w:tcMar>',
        '<w:tcBorders><w:left w:val="none"/></w:tcBorders>',
    ])('Strict 拒绝 Transitional 单元格属性 %s', (xml) =>
        expect(() => table(`<w:tr>${cell(xml)}</w:tr>`, strictWord)).toThrowError(hostError),
    );
});
