import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import { drawingTextBodyToPlainText, readDrawingTextBody } from '../src/main/text-body.js';

function body(paragraph: string, ns: string = DRAWINGML_MAIN_NS) {
    return readXml(
        `<x:txPr xmlns:x="urn:host" xmlns:a="${ns}"><a:bodyPr/><a:p>${paragraph}</a:p></x:txPr>`,
        (r) => {
            r.readRoot();
            return readDrawingTextBody(r, ns, 'INVALID_CHART', '/chart.xml');
        },
    );
}

describe('段落默认字符属性', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '区分段落默认值、文本片段、域和段尾 %s',
        (ns) => {
            const result = body(
                `<a:pPr algn="l"><a:buNone/><x:defRPr/><a:defRPr sz="1750" kern="0" spc="-1.25pt" b="1" baseline="2%">
       <a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:latin typeface="Arial"/>
     </a:defRPr><a:extLst><a:ext uri="x"><x:extra val="1"/></a:ext></a:extLst></a:pPr>
     <a:r><a:rPr b="0" spc="-50"/><a:t>A</a:t></a:r><a:br/>
     <a:fld id="{11111111-1111-1111-1111-111111111111}"><a:rPr kern="400000"/><a:pPr><a:defRPr i="true"/></a:pPr><a:t>B</a:t></a:fld>
     <a:endParaRPr sz="1100" spc="0"/>`,
                ns,
            );
            const p = result.paragraphs[0];
            expect(p?.pPr).toMatchObject({
                algn: 'l',
                defRPr: {
                    sz: 1750,
                    kern: 0,
                    spc: '-1.25pt',
                    b: true,
                    baseline: 2000,
                    latin: { typeface: 'Arial' },
                    fill: { type: 'solidFill', color: { val: 'accent2' } },
                },
                extLst: [{ type: 'unknown', uri: 'x' }],
            });
            expect(p?.pPr?.extLst[0]?.node.child('extra', 'urn:host')?.attr('val')).toBe('1');
            expect(p?.runs).toMatchObject([
                { type: 'r', rPr: { sz: undefined, b: false, spc: -50 } },
                { type: 'br', rPr: undefined },
                { type: 'fld', rPr: { kern: 400000, i: undefined }, pPr: { defRPr: { i: true } } },
            ]);
            expect(p?.endParaRPr).toMatchObject({ sz: 1100, spc: 0 });
            expect(drawingTextBodyToPlainText(result)).toBe('A\nB');
        },
    );
    it('区分无段落属性、空段落属性与空默认字符属性', () => {
        expect(body('').paragraphs[0]?.pPr).toBeUndefined();
        expect(body('<a:pPr/>').paragraphs[0]?.pPr).toMatchObject({
            defRPr: undefined,
            extLst: [],
        });
        expect(body('<a:pPr><a:defRPr/></a:pPr>').paragraphs[0]?.pPr?.defRPr).toMatchObject({
            b: undefined,
            sz: undefined,
        });
    });
    it('区分显式空字体名称和省略，保留字符扩展及下划线', () => {
        const para = body(`<a:pPr><a:defRPr u=" dotDashHeavy ">
          <a:ea typeface=""/><a:extLst><a:ext uri="custom"><x:data/></a:ext></a:extLst>
        </a:defRPr></a:pPr>`).paragraphs[0];
        expect(para?.pPr?.defRPr).toMatchObject({
            u: 'dotDashHeavy',
            ea: { typeface: '' },
            cs: undefined,
            extLst: [{ type: 'unknown', uri: 'custom' }],
        });
        expect(para?.pPr?.extLst).toEqual([]);
    });
    it.each([-400000, 400000])('字符间距边界 %i', (spc) => {
        expect(
            body(`<a:pPr><a:defRPr spc="${spc}"/></a:pPr>`).paragraphs[0]?.pPr?.defRPr?.spc,
        ).toBe(spc);
    });
    it.each([
        '<a:pPr><a:defRPr u="double"/></a:pPr>',
        '<a:pPr><a:defRPr><a:latin/></a:defRPr></a:pPr>',
        '<a:pPr><a:defRPr><a:ea/></a:defRPr></a:pPr>',
        '<a:pPr><a:defRPr><a:cs/></a:defRPr></a:pPr>',
        '<a:pPr><a:defRPr><a:extLst><a:ext/></a:extLst></a:defRPr></a:pPr>',
        '<a:pPr><a:buNone/><a:buChar char="x"/></a:pPr>',
        '<a:pPr><a:defRPr><a:latin typeface="A"/><a:noFill/></a:defRPr></a:pPr>',
        '<a:pPr><a:defRPr><a:other/></a:defRPr></a:pPr>',
        '<a:pPr/><a:pPr/>',
        '<a:br/><a:pPr/>',
        '<a:endParaRPr/><a:br/>',
        '<a:endParaRPr/><a:endParaRPr/>',
        '<a:pPr><a:defRPr/><a:defRPr/></a:pPr>',
        '<a:pPr><a:defRPr/><a:tabLst/></a:pPr>',
        '<a:pPr><a:extLst/><a:defRPr/></a:pPr>',
        '<a:pPr><a:extLst><a:ext/></a:extLst></a:pPr>',
        '<a:pPr><a:defRPr sz="99"/></a:pPr>',
        '<a:pPr><a:defRPr b="yes"/></a:pPr>',
        '<a:pPr><a:defRPr kern="-1"/></a:pPr>',
        '<a:pPr><a:defRPr kern="400001"/></a:pPr>',
        '<a:br><a:rPr spc="400001"/></a:br>',
        '<a:endParaRPr spc="-400001"/>',
        '<a:pPr><a:defRPr spc="1.5"/></a:pPr>',
        '<a:pPr><a:defRPr spc="1px"/></a:pPr>',
        '<a:pPr><a:defRPr spc=" 1.25pt "/></a:pPr>',
        '<a:pPr><a:defRPr><a:noFill/><a:solidFill/></a:defRPr></a:pPr>',
        '<a:pPr><a:defRPr><a:latin typeface="A"/><a:latin typeface="B"/></a:defRPr></a:pPr>',
    ])('拒绝畸形的段落或字符声明 %s', (content) => {
        expect(() => body(content)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});
