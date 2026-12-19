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
    const entry = model.extLst[0];
    expect(entry?.type === 'unknown' && entry.node.children()[0]?.namespace).toBe('urn:test');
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

const discard = '{E76CE94A-603C-4142-B9EB-6D1370010A27}';
const dpi = '{D31A062A-798A-4329-ABDD-BBA856620510}';
function image(uri: string, body: string) {
    return `<p:ext uri=" ${uri} " xmlns:i="http://schemas.microsoft.com/office/powerpoint/2010/main">${body}</p:ext>`;
}
it.each([true, false])(
    '仅在属性 Part 根级识别图片设置，保留重复声明和未知扩展，Strict=%s',
    (strict) => {
        const zero = image(dpi, '<i:defaultImageDpi val="0"/>');
        const unknown = image('other', '<i:defaultImageDpi/>');
        const props = read(
            `<p:prnPr><p:extLst>${zero}</p:extLst></p:prnPr><p:extLst>${zero}${unknown}${image(discard, '<i:discardImageEditData val="true"/>')}${image(dpi, '<i:defaultImageDpi val="4294967295"/>')}</p:extLst>`,
            strict,
        );
        expect(props.prnPr?.extLst[0]?.node.children()[0]?.name).toBe('defaultImageDpi');
        expect(props.extLst).toMatchObject([
            { type: 'defaultImageDpi', uri: dpi, val: 0 },
            { type: 'unknown', uri: 'other' },
            { type: 'discardImageEditData', uri: discard, val: true },
            { type: 'defaultImageDpi', uri: dpi, val: 4294967295 },
        ]);
    },
);
it.each([
    image(dpi, ''),
    image(dpi, '<p:defaultImageDpi val="1"/>'),
    image(dpi, '<i:discardImageEditData val="1"/>'),
    image(dpi, '<i:defaultImageDpi/>'),
    image(dpi, '<i:defaultImageDpi val="4294967296"/>'),
    image(dpi, '<i:defaultImageDpi val="-1"/>'),
    image(dpi, '<i:defaultImageDpi val="1"/><i:defaultImageDpi val="2"/>'),
    image(discard, '<i:discardImageEditData val="2"/>'),
    image(discard, '<i:discardImageEditData/>'),
    image(discard, '<i:discardImageEditData val="0"><i:child/></i:discardImageEditData>'),
])('拒绝图片设置中的结构或属性错误 %#', (item) => {
    expect(() => read(`<p:extLst>${item}</p:extLst>`)).toThrowError(
        expect.objectContaining({ code: 'INVALID_PRESENTATION_PROPERTIES', path: '/test.xml' }),
    );
});

const chart = '{FD5EFAAD-0ECE-453E-9831-46B23BE46B34}';
const browse = '{F99C55AA-B7CB-42B0-86F8-08522FDF87E8}';
const laser = '{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}';
const controls = '{2FDB2607-1784-4EEB-B798-7EB5836EED8A}';
function entry(uri: string, body: string) {
    return `<p:ext uri="${uri}" xmlns:x="http://schemas.microsoft.com/office/powerpoint/2010/main" xmlns:y="http://schemas.microsoft.com/office/powerpoint/2012/main" xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main">${body}</p:ext>`;
}
it.each([true, false])(
    '按宿主区分放映和图表扩展，保留省略态、转换与重复声明，Strict=%s',
    (strict) => {
        const track = entry(chart, '<y:chartTrackingRefBased val="false"/>');
        const status = entry(browse, '<x:browseMode/>');
        const media = entry(controls, '<x:showMediaCtrls val="0"/>');
        const pointer = entry(
            laser,
            '<x:laserClr><d:schemeClr val="accent1"><d:alpha val="50000"/></d:schemeClr></x:laserClr>',
        );
        const props = read(
            `<p:showPr><p:extLst>${status}${pointer}${media}${track}${entry(browse, '<x:browseMode showStatus="true"/>')}</p:extLst></p:showPr><p:extLst>${track}${media}${track}</p:extLst>`,
            strict,
        );
        expect(props.extLst).toMatchObject([
            { type: 'chartTrackingRefBased', uri: chart, val: false },
            { type: 'unknown', uri: controls },
            { type: 'chartTrackingRefBased', val: false },
        ]);
        const list = props.showPr?.extLst;
        expect(list).toMatchObject([
            { type: 'browseMode', uri: browse, showStatus: undefined },
            {
                type: 'laserClr',
                uri: laser,
                color: {
                    type: 'schemeClr',
                    val: 'accent1',
                    transforms: [{ type: 'alpha', val: 50000 }],
                },
            },
            { type: 'showMediaCtrls', uri: controls, val: false },
            { type: 'unknown', uri: chart },
            { type: 'browseMode', showStatus: true },
        ]);
        const unknown = list?.[3];
        expect(unknown?.type === 'unknown' && unknown.node.children()[0]?.name).toBe(
            'chartTrackingRefBased',
        );
    },
);
it.each(
    [
        entry(controls, '<x:showMediaCtrls/>'),
        entry(controls, '<x:showMediaCtrls val="on"/>'),
        entry(controls, '<x:showMediaCtrls val="1"><x:item/></x:showMediaCtrls>'),
        entry(laser, '<x:laserClr/>'),
        entry(laser, `<x:laserClr>${color}${color}</x:laserClr>`),
        entry(browse, ''),
        entry(browse, '<x:browseMode/><x:browseMode/>'),
        entry(browse, '<x:browseMode showStatus="2"/>'),
        entry(browse, '<y:browseMode/>'),
        entry(controls, '<x:browseMode/>'),
    ]
        .map((item) => `<p:showPr><p:extLst>${item}</p:extLst></p:showPr>`)
        .concat(
            [
                '<y:chartTrackingRefBased/>',
                '<y:chartTrackingRefBased val="2"/>',
                '<x:chartTrackingRefBased val="0"/>',
            ].map((item) => `<p:extLst>${entry(chart, item)}</p:extLst>`),
        ),
)('拒绝已知扩展内的错误命名空间、数量、颜色或布尔声明 %#', (body) => {
    expect(() => read(body)).toThrow(
        expect.objectContaining({ code: 'INVALID_PRESENTATION_PROPERTIES', path: '/test.xml' }),
    );
});
