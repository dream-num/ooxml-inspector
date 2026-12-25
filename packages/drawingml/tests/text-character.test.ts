import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    drawingTextBodyToPlainText,
    readDrawingTextBody,
} from '../src/index.js';

function text(content: string, ns: string = DRAWINGML_MAIN_NS) {
    return readXml(
        `<x:txBody xmlns:x="urn:host" xmlns:a="${ns}"><a:bodyPr/><a:p>${content}</a:p></x:txBody>`,
        (r) => {
            r.readRoot();
            return readDrawingTextBody(r, ns, 'INVALID_CHART', '/chart.xml');
        },
    );
}

function props(attrs = '', children = '', ns: string = DRAWINGML_MAIN_NS) {
    return text(`<a:pPr><a:defRPr ${attrs}>${children}</a:defRPr></a:pPr>`, ns).paragraphs[0]?.pPr
        ?.defRPr;
}

describe('绘图文本的字符格式', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '保留段落、片段、换行、域和段尾各自的声明 %s',
        (ns) => {
            const body = text(
                `<a:pPr rtl="0"><a:defRPr cap=" all " kumimoji="1" normalizeH="false" noProof="0" dirty="true" err="false" smtClean="1" smtId="0" bmk=" a ">
          <a:ln w="12700"/><a:noFill/><a:highlight><a:schemeClr val="accent2"><a:tint val="10%"/></a:schemeClr></a:highlight>
          <a:uLn w="9525"/><a:uFill><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:uFill>
          <a:latin typeface="A"/><a:rtl/><a:extLst><a:ext uri="last"/></a:extLst>
        </a:defRPr></a:pPr>
        <a:r><a:rPr cap="small" normalizeH="1" bmk=""><a:uLnTx/><a:uFillTx/><a:rtl val="1"/></a:rPr><a:t>Hello</a:t></a:r>
        <a:br><a:rPr cap="none"><a:rtl val="false"/></a:rPr></a:br>
        <a:fld id="{11111111-1111-1111-1111-111111111111}"><a:rPr dirty="0" err="1" smtId="4294967295" smtClean="false"/><a:t>Q1</a:t></a:fld>
        <a:endParaRPr noProof="true" kumimoji="0"><a:uFill><a:noFill/></a:uFill></a:endParaRPr>`,
                ns,
            );
            const p = body.paragraphs[0];
            expect(p?.pPr).toMatchObject({
                rtl: false,
                defRPr: {
                    cap: 'all',
                    kumimoji: true,
                    normalizeH: false,
                    noProof: false,
                    dirty: true,
                    err: false,
                    smtClean: true,
                    smtId: 0,
                    bmk: ' a ',
                    ln: { w: 12700 },
                    fill: { type: 'noFill' },
                    highlight: {
                        type: 'schemeClr',
                        val: 'accent2',
                        transforms: [{ type: 'tint', val: 10000 }],
                    },
                    underlineLine: { type: 'uLn', ln: { w: 9525 } },
                    underlineFill: {
                        type: 'uFill',
                        fill: { type: 'solidFill', color: { val: '123456' } },
                    },
                    latin: { typeface: 'A' },
                    rtl: { val: undefined },
                    extLst: [{ uri: 'last' }],
                },
            });
            expect(p?.runs).toMatchObject([
                {
                    rPr: {
                        cap: 'small',
                        normalizeH: true,
                        bmk: '',
                        underlineLine: { type: 'uLnTx' },
                        underlineFill: { type: 'uFillTx' },
                        rtl: { val: true },
                    },
                },
                { rPr: { cap: 'none', rtl: { val: false } } },
                { rPr: { dirty: false, err: true, smtId: 4294967295, smtClean: false } },
            ]);
            expect(p?.endParaRPr).toMatchObject({
                noProof: true,
                kumimoji: false,
                underlineLine: undefined,
                underlineFill: { type: 'uFill', fill: { type: 'noFill' } },
            });
            expect(drawingTextBodyToPlainText(body)).toBe('Hello\nQ1');
        },
    );

    it('省略的属性不补默认值，跳过其他命名空间的同名元素', () => {
        expect(props('', '<x:ln/><x:highlight/><x:uLn/><x:uFill/><x:rtl/>')).toMatchObject({
            kumimoji: undefined,
            cap: undefined,
            normalizeH: undefined,
            noProof: undefined,
            dirty: undefined,
            err: undefined,
            smtClean: undefined,
            smtId: undefined,
            bmk: undefined,
            ln: undefined,
            highlight: undefined,
            underlineLine: undefined,
            underlineFill: undefined,
            rtl: undefined,
        });
    });
    it('保留空线条、跟随文字的填充和显式零', () => {
        expect(props('smtId="-0"', '<a:ln/><a:uLn/><a:uFillTx/>')).toMatchObject({
            smtId: 0,
            ln: { w: undefined },
            underlineLine: { type: 'uLn', ln: { w: undefined } },
            underlineFill: { type: 'uFillTx' },
        });
    });
    it.each(['on', 'off'])('仅 Transitional 接受 rtl 的 %s', (val) => {
        const child = `<a:rtl val="${val}"/>`;
        expect(props('', child)?.rtl).toStrictEqual({ val: val === 'on' });
        expect(() => props('', child, DRAWINGML_MAIN_STRICT_NS)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
    it.each([
        'cap="All"',
        'cap=""',
        'smtId="-1"',
        'smtId="4294967296"',
        'smtId="1.2"',
        ...['kumimoji', 'normalizeH', 'noProof', 'dirty', 'err', 'smtClean'].map(
            (k) => `${k}="on"`,
        ),
    ])('拒绝无效属性 %s', (attr) => {
        expect(() => props(attr)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
    it.each([
        '<a:ln w="-1"/>',
        '<a:highlight/>',
        '<a:highlight><a:srgbClr val="123"/></a:highlight>',
        '<a:highlight><a:srgbClr val="123456"/><a:schemeClr val="tx1"/></a:highlight>',
        '<a:uLn w="-1"/>',
        '<a:uLnTx><a:ln/></a:uLnTx>',
        '<a:uFillTx><a:noFill/></a:uFillTx>',
        '<a:uFill/>',
        '<a:uFill><a:noFill/><a:grpFill/></a:uFill>',
        '<a:uFill><a:ln/></a:uFill>',
        '<a:uLnTx/><a:uLn/>',
        '<a:uFillTx/><a:uFill/>',
        '<a:uFillTx/><a:uLnTx/>',
        '<a:rtl val="yes"/>',
        '<a:rtl val=" on "/>',
        '<a:rtl><a:ln/></a:rtl>',
        '<a:rtl/><a:rtl/>',
    ])('拒绝无效字符子元素 %s', (content) => {
        expect(() => props('', content)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});

describe('文字效果声明', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '区分省略和空列表，独立读取默认、片段与段尾效果 %s',
        (ns) => {
            const body = text(
                `<a:pPr><a:defRPr><a:effectLst><a:glow rad="12700"><a:schemeClr val="accent1"/></a:glow></a:effectLst></a:defRPr></a:pPr>
 <a:r><a:rPr><a:noFill/><a:effectLst/><a:highlight><a:srgbClr val="445566"/></a:highlight></a:rPr><a:t>A</a:t></a:r>
 <a:r><a:rPr/><a:t>B</a:t></a:r>
 <a:endParaRPr><a:effectLst><a:outerShdw dist="76200"><a:srgbClr val="000000"/></a:outerShdw><a:softEdge rad="0"/></a:effectLst></a:endParaRPr>`,
                ns,
            );
            const paragraph = body.paragraphs[0];
            expect(paragraph?.pPr?.defRPr?.effectLst?.glow).toMatchObject({
                rad: 12700,
                color: { type: 'schemeClr', val: 'accent1' },
            });
            expect(paragraph?.runs[0]?.rPr?.effectLst).toStrictEqual({
                glow: undefined,
                blur: undefined,
                fillOverlay: undefined,
                innerShdw: undefined,
                prstShdw: undefined,
                reflection: undefined,
                outerShdw: undefined,
                softEdge: undefined,
            });
            expect(paragraph?.runs[1]?.rPr?.effectLst).toBeUndefined();
            expect(paragraph?.endParaRPr?.effectLst).toMatchObject({
                outerShdw: { dist: 76200 },
                softEdge: { rad: 0 },
            });
            expect(drawingTextBodyToPlainText(body)).toBe('AB');
        },
    );
    it.each([
        '<a:effectLst/><a:effectDag/>',
        '<a:effectLst/><a:effectLst/>',
        '<a:effectLst/><a:noFill/>',
        '<a:effectLst><a:softEdge/></a:effectLst>',
        '<a:effectLst><a:glow/></a:effectLst>',
        '<a:effectLst><a:softEdge rad="1"/><a:blur/></a:effectLst>',
    ])('按宿主路径拒绝效果声明错误 %s', (children) => {
        expect(() => props('', children)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});

it.each([
    [DRAWINGML_MAIN_NS, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'],
    [DRAWINGML_MAIN_STRICT_NS, 'http://purl.oclc.org/ooxml/officeDocument/relationships'],
] as const)('字符点击和悬停声明互相独立，不计算继承 %s', (ns, rel) => {
    const body = text(
        `<a:pPr><a:defRPr><a:hlinkClick action="go"/></a:defRPr></a:pPr>
 <a:r><a:rPr xmlns:r="${rel}"><a:hlinkClick r:id=""/><a:hlinkMouseOver r:id="hover" tooltip="tip"><a:snd r:embed="audio"/><a:extLst><a:ext uri="extra"/></a:extLst></a:hlinkMouseOver></a:rPr><a:t>North</a:t></a:r>
 <a:r><a:rPr/><a:t>South</a:t></a:r><a:endParaRPr><a:hlinkMouseOver action="end"/></a:endParaRPr>`,
        ns,
    );
    expect(drawingTextBodyToPlainText(body)).toBe('NorthSouth');
    expect(body.paragraphs[0]).toMatchObject({
        pPr: { defRPr: { hlinkClick: { action: 'go', rId: undefined } } },
        runs: [
            {
                rPr: {
                    hlinkClick: { rId: '' },
                    hlinkMouseOver: {
                        rId: 'hover',
                        tooltip: 'tip',
                        snd: { embed: 'audio' },
                        extLst: [{ uri: 'extra' }],
                    },
                },
            },
            { rPr: { hlinkClick: undefined, hlinkMouseOver: undefined } },
        ],
        endParaRPr: { hlinkMouseOver: { action: 'end' } },
    });
});
it.each([
    '<a:hlinkClick/><a:hlinkClick/>',
    '<a:hlinkMouseOver/><a:hlinkClick/>',
    '<a:hlinkMouseOver history="bad"/>',
    '<a:hlinkClick><a:snd/></a:hlinkClick>',
])('拒绝非法字符链接 %s', (children) => {
    expect(() => props('', children)).toThrowError(
        expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
    );
});

describe('字符效果图', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '按序保留嵌套、引用与多个外阴影 %s',
        (ns) => {
            const shadow = (dir: number) =>
                `<a:cont type="tree" name=""><a:effect ref="fillLine"/><a:outerShdw dist="38100" dir="${dir}"><a:srgbClr val="DDBBFF"/></a:outerShdw></a:cont>`;
            const run = text(
                `<a:r><a:rPr><a:effectDag name="">${shadow(13500000)}${shadow(2700000)}<a:effect ref="fillLine"/><a:grayscl/></a:effectDag></a:rPr><a:t>A</a:t></a:r>`,
                ns,
            ).paragraphs[0]?.runs[0]?.rPr;
            expect(run?.effectLst).toBeUndefined();
            expect(run?.effectDag).toMatchObject({
                name: '',
                type: undefined,
                effects: [
                    ...[13500000, 2700000].map((dir) => ({
                        type: 'cont',
                        container: {
                            type: 'tree',
                            name: '',
                            effects: [
                                { type: 'effect', ref: 'fillLine' },
                                {
                                    type: 'outerShdw',
                                    shadow: { dist: 38100, dir, color: { val: 'DDBBFF' } },
                                },
                            ],
                        },
                    })),
                    { type: 'effect', ref: 'fillLine' },
                    { type: 'grayscl' },
                ],
            });
        },
    );
    it('允许根下恰好 32 层容器', () => {
        const nested = '<a:cont>'.repeat(32) + '</a:cont>'.repeat(32);
        expect(props('', `<a:effectDag>${nested}</a:effectDag>`)?.effectDag?.effects).toHaveLength(
            1,
        );
    });
    it('区分缺失、空容器和显式默认值', () => {
        expect(props()?.effectDag).toBeUndefined();
        expect(props('', '<a:effectDag/>')?.effectDag).toStrictEqual({
            type: undefined,
            name: undefined,
            effects: [],
        });
        expect(props('', '<a:effectDag type="sib"/>')?.effectDag?.type).toBe('sib');
    });
    it.each([
        '<a:effect/>',
        '<a:effect ref="x"><a:cont/></a:effect>',
        '<a:cont type="bad"/>',
        '<a:outerShdw/>',
        '<a:bad/>',
        '<a:cont>'.repeat(33) + '</a:cont>'.repeat(33),
    ])('拒绝非法效果图 %#', (items) => {
        expect(() => props('', `<a:effectDag>${items}</a:effectDag>`)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});
