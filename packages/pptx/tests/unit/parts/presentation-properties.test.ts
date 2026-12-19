import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { XmlError } from '@ooxml-inspector/xml';
import { expect, it } from 'vitest';
import { parsePresentationPropertiesPart } from '../../../src/parts/presentation-properties/index.js';
import { invalidSequences, part, snapshot, xml } from '../layout-master.js';

const ext = '<p:extLst><p:ext uri="u"><x:item xmlns:x="urn:test"/></p:ext></p:extLst>';
const color = '<a:srgbClr val="112233"/>';
const pen = `<p:penClr>${color}</p:penClr>`;
function read(body: string, strict = false) {
    return parsePresentationPropertiesPart(part(xml('presentationPr', body, '', strict)));
}

it.each([false, true])('保留两类设置、最近颜色和各层扩展，Strict=%s', (strict) => {
    const model = snapshot(
        () =>
            read(
                `<p:prnPr prnWhat="handouts9" clrMode="gray" hiddenSlides="0" scaleToFitPaper="1" frameSlides="false">${ext}</p:prnPr><p:showPr loop="false" showNarration="1" showAnimation="0" useTimings="true"><p:kiosk restart="4294967295"/><p:sldRg st="0" end="4294967295"/>${pen}${ext}</p:showPr><p:clrMru>${color}<a:schemeClr val="accent2"/>${color}</p:clrMru>${ext}`,
                strict,
            ),
        'presentationPr',
    );
    expect(model).toMatchObject({
        diagnostics: [],
        prnPr: {
            prnWhat: 'handouts9',
            clrMode: 'gray',
            hiddenSlides: false,
            scaleToFitPaper: true,
            frameSlides: false,
            extLst: [{ uri: 'u' }],
        },
        showPr: {
            loop: false,
            showNarration: true,
            showAnimation: false,
            useTimings: true,
            showType: { type: 'kiosk', restart: 4294967295 },
            slideList: { type: 'sldRg', st: 0, end: 4294967295 },
            penClr: { type: 'srgbClr', val: '112233' },
            extLst: [{ uri: 'u' }],
        },
        clrMru: [{ val: '112233' }, { val: 'accent2' }, { val: '112233' }],
        extLst: [{ uri: 'u' }],
    });
    expect(model.extLst[0]?.node.children()[0]?.namespace).toBe('urn:test');
});
it('区分空 Part、显式空容器与默认值', () => {
    expect(read('')).toMatchObject({
        prnPr: undefined,
        showPr: undefined,
        clrMru: undefined,
        extLst: [],
    });
    expect(read('<p:prnPr/><p:showPr/><p:clrMru/>')).toMatchObject({
        prnPr: { prnWhat: undefined, clrMode: undefined, hiddenSlides: undefined },
        showPr: {
            loop: undefined,
            showType: undefined,
            slideList: undefined,
            penClr: undefined,
            extLst: [],
        },
        clrMru: [],
    });
});
it('接受独立的放映模式和范围，不校验引用目标', () => {
    const show = (body: string) => read(`<p:showPr>${body}</p:showPr>`).showPr;
    expect(show('<p:present/><p:sldAll/>')).toMatchObject({
        showType: { type: 'present' },
        slideList: { type: 'sldAll' },
    });
    expect(show('<p:browse showScrollbar="0"/>')?.showType).toEqual({
        type: 'browse',
        showScrollbar: false,
    });
    expect(show('<p:kiosk/>')?.showType).toStrictEqual({ type: 'kiosk', restart: undefined });
    expect(show('<p:custShow id="0"/>')?.slideList).toEqual({ type: 'custShow', id: 0 });
});
it('仅 Transitional 接受开头的网页发布设置，保留原始 XML', () => {
    const web = '<p:htmlPubPr r:id="web"><p:sldAll/></p:htmlPubPr><p:webPr/>';
    expect(read(web).xmlDocument().root.children()[0]?.name).toBe('htmlPubPr');
    expect(() => read(web, true)).toThrowError(
        expect.objectContaining({ code: 'INVALID_PRESENTATION_PROPERTIES' }),
    );
});
it.each([
    ...invalidSequences([
        '<p:htmlPubPr r:id="web"><p:sldAll/></p:htmlPubPr>',
        '<p:webPr/>',
        '<p:prnPr/>',
        '<p:showPr/>',
        '<p:clrMru/>',
        ext,
    ]),
    '<p:bad/>',
    '<p:prnPr prnWhat="handouts5"/>',
    '<p:prnPr clrMode="x"/>',
    '<p:prnPr frameSlides="2"/>',
    '<p:prnPr><p:bad/></p:prnPr>',
    '<p:clrMru><a:bad/></p:clrMru>',
    '<p:extLst><p:ext/></p:extLst>',
    ...[
        ...invalidSequences(['<p:present/>', '<p:sldAll/>', pen, ext]),
        '<p:present/><p:browse/>',
        '<p:sldAll/><p:custShow id="3"/>',
        '<p:present><p:bad/></p:present>',
        '<p:browse showScrollbar="bad"/>',
        '<p:kiosk restart="4294967296"/>',
        '<p:sldRg st="0"/>',
        '<p:sldRg st="-1" end="2"/>',
        '<p:custShow/>',
        '<p:penClr/>',
    ].map((body) => `<p:showPr>${body}</p:showPr>`),
])('拒绝非法属性、顺序或选择组 %#', (body) => {
    expect(() => read(body)).toThrowError(
        expect.objectContaining({ code: 'INVALID_PRESENTATION_PROPERTIES', path: '/test.xml' }),
    );
});
it('保留底层颜色错误原因并透传 XML 错误', () => {
    expect(() => read('<p:showPr><p:penClr/></p:showPr>')).toThrowError(
        expect.objectContaining({ cause: expect.any(DrawingMlError) }),
    );
    expect(() => read('<p:showPr>')).toThrow(XmlError);
});
