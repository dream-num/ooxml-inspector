import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS, readDrawingTextBody } from '../src/index.js';

function paragraph(content: string, ns: string = DRAWINGML_MAIN_NS) {
    return readXml(
        `<x:txBody xmlns:x="urn:host" xmlns:a="${ns}"><a:bodyPr/><a:p>${content}</a:p></x:txBody>`,
        (r) => {
            r.readRoot();
            return readDrawingTextBody(r, ns, 'INVALID_DRAWING', '/drawing.xml').paragraphs[0];
        },
    );
}

describe('DrawingML 字体声明', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '字体按文字类别独立保留，显式默认值与省略可区分 %s',
        (ns) => {
            const p = paragraph(
                `<a:pPr><a:defRPr><a:latin typeface="+mn-lt"/><a:ea typeface=""/></a:defRPr></a:pPr>
        <a:r><a:rPr><x:latin/><a:latin typeface=" A " panose=" 020b0604020202020204 " pitchFamily=" +02 " charset=" 1 "/>
        <a:ea typeface="MS Gothic" charset="-128"/><a:cs typeface="B" pitchFamily="00" charset="127"/>
        <a:sym typeface="Wingdings" charset="2"/><a:extLst><a:ext uri="after"/></a:extLst></a:rPr><a:t>X</a:t></a:r>
        <a:br><a:rPr><a:ea typeface="SimSun" charset="-122"/></a:rPr></a:br>
        <a:fld id="{11111111-1111-1111-1111-111111111111}"><a:rPr><a:sym typeface=""/></a:rPr></a:fld>
        <a:endParaRPr><a:cs typeface="+mj-cs"/></a:endParaRPr>`,
                ns,
            );
            expect(p?.pPr?.defRPr).toMatchObject({
                latin: { typeface: '+mn-lt' },
                ea: { typeface: '', charset: undefined, pitchFamily: undefined, panose: undefined },
                cs: undefined,
                sym: undefined,
            });
            expect(p?.runs[0]?.rPr).toMatchObject({
                latin: {
                    typeface: ' A ',
                    panose: '020b0604020202020204',
                    pitchFamily: 2,
                    charset: 1,
                },
                ea: { typeface: 'MS Gothic', charset: -128 },
                cs: { typeface: 'B', pitchFamily: 0, charset: 127 },
                sym: { typeface: 'Wingdings', charset: 2 },
                extLst: [{ uri: 'after' }],
            });
            expect(p?.runs[1]?.rPr).toMatchObject({ latin: undefined, ea: { charset: -122 } });
            expect(p?.runs[2]?.rPr?.sym?.typeface).toBe('');
            expect(p?.endParaRPr).toMatchObject({ latin: undefined, cs: { typeface: '+mj-cs' } });
        },
    );
    it.each([-128, -111, -84, -1, 0, 1, 2, 3, 7, 16, 34, 82, 99, 127])(
        '接受合法 xsd:byte pitchFamily %i（含原生 Office 写出值）',
        (value) => {
            const p = paragraph(
                `<a:endParaRPr><a:latin typeface="A" pitchFamily="${value}"/></a:endParaRPr>`,
            );
            expect(p?.endParaRPr?.latin?.pitchFamily).toBe(value);
        },
    );
    it.each([
        '<a:sym/>',
        '<a:ea typeface="A" charset="-129"/>',
        '<a:latin typeface="A" charset="128"/>',
        '<a:sym typeface="A" charset="0x86"/>',
        '<a:cs typeface="A" charset=""/>',
        '<a:sym typeface="A" pitchFamily="-129"/>',
        '<a:ea typeface="A" pitchFamily="128"/>',
        '<a:cs typeface="A" pitchFamily="82.0"/>',
        '<a:latin typeface="A" pitchFamily=""/>',
        '<a:ea typeface="A" panose="020B060402020202020"/>',
        '<a:cs typeface="A" panose="020B060402020202020G"/>',
        '<a:sym typeface="A" panose="020B06040202020202040"/>',
        '<a:latin typeface="A"><a:ea typeface="B"/></a:latin>',
        '<a:sym typeface="A"/><a:sym typeface="B"/>',
        '<a:sym typeface="A"/><a:cs typeface="B"/>',
    ])('拒绝无效的字体声明 %s', (xml) => {
        expect(() => paragraph(`<a:pPr><a:defRPr>${xml}</a:defRPr></a:pPr>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});
