import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { XmlError } from '@ooxml-inspector/xml';
import { expect, it } from 'vitest';
import { parseViewPropertiesPart } from '../../../src/parts/view-properties/index.js';
import { invalidSequences, part, snapshot, xml } from '../layout-master.js';

const ext = '<p:extLst><p:ext uri="view"><a:x/></p:ext></p:extLst>';
const sx = '<a:sx n="110" d="100"/>';
const sy = '<a:sy n="-1" d="0"/>';
const scale = `<p:scale>${sx}${sy}</p:scale>`;
const origin = '<p:origin x="-1200" y="1.5cm"/>';
const common = `<p:cViewPr varScale="0">${scale}${origin}</p:cViewPr>`;
const left = '<p:restoredLeft sz="0%" autoAdjust="0"/>';
const top = '<p:restoredTop sz="100%"/>';
const normal = `<p:normalViewPr vertBarState="minimized" horzBarState="maximized" showOutlineIcons="1" snapVertSplitter="0" preferSingleView="1">${left}${top}${ext}</p:normalViewPr>`;
function slide(body: string) {
    return `<p:slideViewPr><p:cSldViewPr showGuides="1" snapToGrid="0" snapToObjects="1">${body}</p:cSldViewPr>${ext}</p:slideViewPr>`;
}
const outline = `<p:outlineViewPr>${common}<p:sldLst><p:sld r:id="z"/><p:sld r:id="z" collapse="1"/></p:sldLst>${ext}</p:outlineViewPr>`;
const children = [
    normal,
    slide(
        `${common}<p:guideLst><p:guide/><p:guide orient="horz" pos="-2147483648"/><p:guide pos="2pt"/></p:guideLst>`,
    ),
    outline,
    `<p:notesTextViewPr>${common}${ext}</p:notesTextViewPr>`,
    `<p:sorterViewPr showFormatting="0">${common}</p:sorterViewPr>`,
    `<p:notesViewPr><p:cSldViewPr>${common}<p:guideLst/></p:cSldViewPr></p:notesViewPr>`,
    '<p:gridSpacing cx="0" cy="27273042316900"/>',
    ext,
];
function read(body: string, strict = false, attrs = '') {
    return parseViewPropertiesPart(part(xml('viewPr', body, attrs, strict)));
}

it.each([true, false])('保留六种视图、坐标、声明顺序与空容器，Strict=%s', (strict) => {
    const model = snapshot(
        () => read(children.join(''), strict, 'lastView="sldSorterView" showComments="false"'),
        'viewPr',
    );
    expect(model).toMatchObject({
        lastView: 'sldSorterView',
        showComments: false,
        diagnostics: [],
        normalViewPr: {
            vertBarState: 'minimized',
            horzBarState: 'maximized',
            showOutlineIcons: true,
            snapVertSplitter: false,
            preferSingleView: true,
            restoredLeft: { sz: 0, autoAdjust: false },
            restoredTop: { sz: 100000, autoAdjust: undefined },
            extLst: [{ uri: 'view' }],
        },
        slideViewPr: {
            cSldViewPr: {
                showGuides: true,
                snapToGrid: false,
                snapToObjects: true,
                cViewPr: {
                    varScale: false,
                    scale: { sx: { n: '110', d: '100' }, sy: { n: '-1', d: '0' } },
                    origin: { x: -1200, y: '1.5cm' },
                },
                guideLst: [
                    { orient: undefined, pos: undefined },
                    { orient: 'horz', pos: -2147483648 },
                    { orient: undefined, pos: '2pt' },
                ],
            },
            extLst: [{ uri: 'view' }],
        },
        outlineViewPr: {
            sldLst: [
                { rId: 'z', collapse: undefined },
                { rId: 'z', collapse: true },
            ],
        },
        notesTextViewPr: { extLst: [{ uri: 'view' }] },
        sorterViewPr: { showFormatting: false },
        notesViewPr: { cSldViewPr: { guideLst: [] } },
        gridSpacing: { cx: 0, cy: 27273042316900 },
        extLst: [{ uri: 'view' }],
    });
    expect(model.extLst[0]?.node.children()[0]?.name).toBe('x');
});
it('不补默认视图与参考线，区分缺省与显式空大纲列表', () => {
    expect(read('')).toMatchObject({
        lastView: undefined,
        showComments: undefined,
        gridSpacing: undefined,
        normalViewPr: undefined,
        extLst: [],
    });
    expect(read(slide(common)).slideViewPr?.cSldViewPr.guideLst).toBeUndefined();
    expect(
        read(`<p:outlineViewPr>${common}</p:outlineViewPr>`).outlineViewPr?.sldLst,
    ).toBeUndefined();
    expect(
        read(`<p:outlineViewPr>${common}<p:sldLst/></p:outlineViewPr>`).outlineViewPr?.sldLst,
    ).toEqual([]);
});
it('窗格比例按千分之一百分点读取，Strict 不接受整数编码', () => {
    const body = normal.replace('0%" autoAdjust', '15611" autoAdjust').replace('100%', '12.34%');
    expect(read(body).normalViewPr).toMatchObject({
        restoredLeft: { sz: 15611 },
        restoredTop: { sz: 12340 },
    });
    expect(() => read(body, true)).toThrowError(
        expect.objectContaining({ cause: expect.any(DrawingMlError) }),
    );
});
it.each([
    ...invalidSequences(children),
    '<p:unknown/>',
    '<p:normalViewPr/>',
    normal.replace(left, ''),
    normal.replace(top, ''),
    normal.replace('100%', '100.01%'),
    normal.replace('100%', '100001'),
    normal.replace('100%', '-1'),
    normal.replace('minimized', 'missing'),
    '<p:slideViewPr/>',
    slide(''),
    slide(common.replace(scale, '')),
    slide(common.replace(origin, '')),
    slide(common.replace(origin, '<p:origin/>')),
    slide(common.replace(scale, `<p:scale>${sy}${sx}</p:scale>`)),
    slide(`${common}<p:guideLst><p:guide orient="bad"/></p:guideLst>`),
    slide(`${common}<p:guideLst><p:guide pos="2147483648"/></p:guideLst>`),
    outline.replace('r:id="z"', 'id="z"'),
    outline.replace('collapse="1"', 'collapse="bad"'),
    outline.replaceAll('outlineViewPr', 'notesTextViewPr'),
    '<p:gridSpacing cx="-1" cy="1"/>',
    '<p:extLst><p:ext/></p:extLst>',
])('拒绝缺项、非法词法、重复与乱序 %#', (body) => {
    expect(() => read(body)).toThrowError(
        expect.objectContaining({ code: 'INVALID_VIEW_PROPERTIES', path: '/test.xml' }),
    );
});
it('根属性错误使用宿主错误码，保留 XML 错误', () => {
    expect(() => read('', false, 'lastView="normal"')).toThrowError(
        expect.objectContaining({ code: 'INVALID_VIEW_PROPERTIES' }),
    );
    expect(() => read('<p:extLst>')).toThrow(XmlError);
});
