import { XmlError } from '@ooxml-inspector/xml';
import { strToU8 } from 'fflate';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { type ChartExPart, type ChartPart, DrawingMlError, openDocument } from '../../src/index.js';
import {
    alternate,
    anchor,
    cx,
    group,
    inline,
    namespaces,
    picture,
    relNs,
    shape,
    strictRelNs,
    textbox,
    wne,
    wpg,
    wps,
} from '../drawing.js';
import { documentXml, makePackage, strictWord, word } from '../package.js';

afterEach(() => vi.restoreAllMocks());

const chartExType = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
const chartEx = `<chartSpace xmlns="${cx}"><chartData><data id="1"><numDim type="val"><f>x</f></numDim></data></chartData><chart><plotArea><plotAreaRegion/></plotArea></chart></chartSpace>`;
function chart(strict = false, content = '') {
    const ns = strict
        ? 'http://purl.oclc.org/ooxml/drawingml/chart'
        : 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    return `<chartSpace xmlns="${ns}"><chart><plotArea><pieChart>${content}</pieChart></plotArea></chart></chartSpace>`;
}
const chartRef = (id = 'ch') => `<c:chart r:id="${id}"/>`;
const exRef = (id = 'ex') => `<cx:chart old:id="${id}"/>`;
const drawing = (items: string) => `<w:drawing>${items}</w:drawing>`;
const paragraph = (content: string) => `<w:p><w:r>${content}</w:r></w:p>`;
const table = (blocks: string) =>
    `<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>${blocks}</w:tc></w:tr></w:tbl>`;

function rel(id: string, type: string, target: string) {
    return `<Relationship Id="${id}" Type="${type}" Target="${target}" ${target.startsWith('https:') ? 'TargetMode="External"' : ''}/>`;
}
function rels(content: string) {
    return `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${content}</Relationships>`;
}
function open(body: string, links = '', files: Record<string, string> = {}, strict = false) {
    const path = 'custom/main.xml';
    return openDocument(
        makePackage({
            path,
            xml: documentXml(
                `<w:body>${body}</w:body>`,
                namespaces(strict),
                strict ? strictWord : word,
            ),
            relationships: rel('doc', `${strict ? strictRelNs : relNs}/officeDocument`, path),
            entries: {
                'custom/_rels/main.xml.rels': strToU8(rels(links)),
                ...Object.fromEntries(
                    Object.entries(files).map(([name, xml]) => [name, strToU8(xml)]),
                ),
            },
        }),
    );
}
const imageError = (path = '/custom/main.xml') =>
    expect.objectContaining({ name: 'DocxError', code: 'INVALID_IMAGE', path });
const chartError = (path = '/custom/main.xml') =>
    expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_CHART', path });

describe('主文档形状与文本框', () => {
    it.each([false, true])(
        '保留形状与组合的兼容分支，正文文本和媒体枚举不进入绘图内部，Strict=%s',
        (strict) => {
            const media = drawing(inline(picture()) + inline(chartRef()) + inline(exRef()));
            const content = textbox(paragraph(`<w:t>框内</w:t>${media}`)).replaceAll(
                'w:txbxContent',
                strict ? 'wne:txbxContent' : 'w:txbxContent',
            );
            const first = shape(content).replace('<wps:txbx>', '<wps:txbx id="7">');
            const next = shape('<wps:linkedTxbx id="7" seq="1"/>');
            const members = group(group(picture('nested') + next, 'grpSp'));
            const choice = alternate(
                drawing(inline(first).replace('urn:test', wps)),
                '<w:t>回退</w:t>',
            ).replace('Requires="w"', 'Requires="wps"');
            const second = alternate(
                drawing(anchor(undefined, members).replace('urn:test', wpg)),
                '',
            ).replace('Requires="w"', 'Requires="wpg"');
            const doc = open(
                paragraph(`<w:t>正文</w:t>${choice}${second}${drawing(inline(first))}`),
                '',
                {},
                strict,
            );
            const block = doc.parts.document.body?.blocks[0];
            const run = block?.type === 'paragraph' && block.paragraph.content[0];
            if (!run || run.type !== 'run') throw new Error('缺少正文片段');
            const [, one, two] = run.run.content;
            if (one?.type !== 'alternateContent' || two?.type !== 'alternateContent')
                throw new Error('缺少兼容分支');
            const firstChoice = one.alternateContent.choices[0];
            const groupChoice = two.alternateContent.choices[0];
            expect(firstChoice?.requiresNamespaces).toEqual([wps]);
            expect(groupChoice?.requiresNamespaces).toEqual([wpg]);
            const firstDrawing = firstChoice?.content[0];
            const groupDrawing = groupChoice?.content[0];
            if (firstDrawing?.type !== 'drawing' || groupDrawing?.type !== 'drawing')
                throw new Error('缺少分支内绘图');
            expect(firstDrawing.drawing.items[0]).toMatchObject({
                type: 'inline',
                graphic: { uri: wps, shape: { txbx: { id: 7, blocks: [{ type: 'paragraph' }] } } },
            });
            expect(groupDrawing.drawing.items[0]).toMatchObject({
                type: 'anchor',
                graphic: {
                    uri: wpg,
                    group: {
                        items: [
                            {
                                type: 'group',
                                group: {
                                    items: [
                                        { type: 'picture' },
                                        { type: 'shape', shape: { linkedTxbx: { id: 7, seq: 1 } } },
                                    ],
                                },
                            },
                        ],
                    },
                },
            });
            expect(two.alternateContent.fallback?.content).toEqual([]);
            expect(doc.paragraphs()[0]?.text()).toBe('正文回退');
            expect(doc.text()).toBe('正文回退');
            expect(doc.parts.embeddedPictures()).toEqual([]);
            expect(doc.parts.charts()).toEqual([]);
            expect(doc.parts.chartExs()).toEqual([]);
            expect(doc.diagnostics()).toEqual([]);
        },
    );

    it('Strict 兼容 Word 重存的 wp:wsp 与 wne:txbxContent，标记输入中的 Strict w:txbxContent', () => {
        const content = shape(textbox(paragraph('<w:t>StrictW</w:t>')));
        const saved = content
            .replaceAll('wps:', 'wp:')
            .replaceAll('w:txbxContent', 'wne:txbxContent');
        const doc = open(
            paragraph(drawing(inline(content) + inline(saved).replace('urn:test', wps))),
            '',
            {},
            true,
        );
        const block = doc.parts.document.body?.blocks[0];
        const run = block?.type === 'paragraph' && block.paragraph.content[0];
        if (!run || run.type !== 'run') throw new Error('缺少正文片段');
        const item = run.run.content[0];
        if (item?.type !== 'drawing') throw new Error('缺少绘图');
        const txbx = (namespace: string) => ({
            txbxContent: [{ namespace, blockCount: 1 }],
            blocks: [{ paragraph: { content: [{ run: { content: [{ text: 'StrictW' }] } }] } }],
        });
        expect(item.drawing.items).toMatchObject([
            { graphic: { shape: { txbx: txbx(strictWord) } } },
            { graphic: { uri: wps, shape: { txbx: txbx(wne) } } },
        ]);
        expect(doc.diagnostics()).toMatchObject([
            { code: 'UNEXPECTED_ELEMENT', element: 'txbxContent', path: '/custom/main.xml' },
        ]);
    });

    it('即使门面选择回退也校验组合内的形状，保留主文档错误和原因', () => {
        const invalid = group(shape().replace('bodyPr', 'bodyPr numCol="0"'));
        const xml = alternate(drawing(inline(invalid)), '').replace(
            'Requires="w"',
            'Requires="wpg"',
        );
        expect(() => open(paragraph(xml))).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DOCUMENT',
                path: '/custom/main.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
});

describe('正文媒体与图表下钻', () => {
    it('同一 graphicData 中的图片与两类图表分别解析各自的关系', () => {
        const doc = open(
            paragraph(drawing(inline(picture() + chartRef() + exRef()))),
            rel('im', `${relNs}/image`, 'image.png') +
                rel('ch', `${relNs}/chart`, 'chart.xml') +
                rel('ex', chartExType, 'chartEx.xml'),
            { 'custom/image.png': 'a', 'custom/chart.xml': chart(), 'custom/chartEx.xml': chartEx },
        );
        expect(doc.parts.embeddedPictures()).toMatchObject([{ path: '/custom/image.png' }]);
        expect(doc.parts.charts()).toMatchObject([{ path: '/custom/chart.xml' }]);
        expect(doc.parts.chartExs()).toMatchObject([{ path: '/custom/chartEx.xml' }]);
    });

    it.each([false, true])('按文档和全部分支顺序读取，跨关系复用目标，Strict=%s', (strict) => {
        const ns = strict ? strictRelNs : relNs;
        const group = (id: string) =>
            inline(picture(`i${id}`)) +
            anchor(undefined, chartRef(`c${id}`)) +
            inline(exRef(`x${id}`));
        const wrapped = alternate(
            drawing(group('2')),
            drawing(alternate(group('1'), group('2'))),
        ).replace(
            '<mc:Fallback>',
            `<mc:Choice Requires="cx">${drawing(group('3'))}</mc:Choice><mc:Fallback>`,
        );
        const nested = table(
            table(
                `<w:p><w:hyperlink><w:fldSimple w:instr=" PAGE "><w:r>${wrapped}</w:r></w:fldSimple></w:hyperlink></w:p>`,
            ),
        );
        const body = paragraph(drawing(group('1'))) + nested + paragraph(drawing(group('3')));
        const links = [3, 2, 1]
            .map((i) => {
                const n = i === 3 ? 1 : i;
                return (
                    rel(`i${i}`, `${ns}/image`, `../i${n}.png`) +
                    rel(`c${i}`, `${ns}/chart`, `../c${n}.xml`) +
                    rel(`x${i}`, chartExType, `../x${n}.xml`)
                );
            })
            .join('');
        const doc = open(
            body,
            links,
            {
                'i1.png': 'a',
                'i2.png': 'b',
                'c1.xml': chart(strict),
                'c2.xml': chart(strict),
                'x1.xml': chartEx,
                'x2.xml': chartEx,
            },
            strict,
        );
        const image = doc.rawPackage.part('/i1.png');
        if (!image) throw new Error('缺少图片');
        const bytes = vi.spyOn(image, 'bytes');
        const { parts } = doc;
        expect(doc.diagnostics()).toEqual([]);
        expect(parts.embeddedImage(doc.rawPart, 'i3')).toBe(image);
        for (const [load, prefix, ext] of [
            [parts.embeddedPictures, 'i', 'png'],
            [parts.charts, 'c', 'xml'],
            [parts.chartExs, 'x', 'xml'],
        ] as const) {
            const targets = load();
            expect(targets.map((t) => t.path)).toEqual(
                [1, 2, 1, 1, 2, 1].map((i) => `/${prefix}${i}.${ext}`),
            );
            expect(targets[2]).toBe(targets[0]);
            expect(targets[4]).toBe(targets[1]);
            expect(load()).toBe(targets);
        }
        expect(bytes).not.toHaveBeenCalled();
    });
    it('仅沿调用方指定的页眉关系定位图片，拒绝来自其他包的同路径来源', () => {
        const doc = open(
            paragraph(
                drawing(
                    inline(picture().replace('r:embed', 'r:link')) +
                        inline('<wp14:unknown><c:chart/></wp14:unknown>'),
                ),
            ),
            rel('h', `${relNs}/header`, 'h.xml'),
            {
                'custom/h.xml': `<w:hdr xmlns:w="${word}" ${namespaces()}>${paragraph(drawing(inline(picture())))}</w:hdr>`,
                'custom/_rels/h.xml.rels': rels(rel('im', `${relNs}/image`, '../a.png')),
                'a.png': 'a',
            },
        );
        const header = doc.parts.header('h');
        expect(header.blocks).toMatchObject([
            { paragraph: { content: [{ run: { content: [{ type: 'drawing' }] } }] } },
        ]);
        expect(doc.parts.embeddedImage(header.rawPart, 'im').path).toBe('/a.png');
        const foreign = open('', rel('im', `${relNs}/image`, '../a.png'), { 'a.png': 'a' });
        expect(() => doc.parts.embeddedImage(foreign.rawPart, 'im')).toThrowError(imageError());
        expect(doc.xmlDocument().findFirst('unknown')?.rawStr()).toContain('c:chart');
        for (const load of [doc.parts.embeddedPictures, doc.parts.charts, doc.parts.chartExs]) {
            expect(load()).toEqual([]);
            expect(load()).toBe(load());
        }
    });
    it('主文档在打开时校验回退绘图并保留下层错误', () => {
        const bad = inline().replace('id="1"', '');
        expect(() => open(paragraph(alternate('<w:t/>', drawing(bad))))).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DOCUMENT',
                path: '/custom/main.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
    });

    it('正文图片关系查询失败后重试，成功后不再遍历', () => {
        const doc = open(
            paragraph(drawing(inline(picture()))),
            rel('im', `${relNs}/image`, 'a.png'),
            { 'custom/a.png': 'a' },
        );
        const spy = vi.spyOn(doc.rawPart, 'relationship').mockReturnValueOnce(undefined);
        expect(doc.parts.embeddedPictures).toThrowError(imageError());
        const pictures = doc.parts.embeddedPictures();
        expect(pictures[0]?.path).toBe('/custom/a.png');
        expect(doc.parts.embeddedPictures()).toBe(pictures);
        expect(spy).toHaveBeenCalledTimes(2);
    });

    it.each(['header', 'footer'])('在读取 %s 时包装 DrawingML 错误并保留 cause', (kind) => {
        const root = kind === 'header' ? 'hdr' : 'ftr';
        const doc = open('', rel('h', `${relNs}/${kind}`, 'h.xml'), {
            'custom/h.xml': `<w:${root} xmlns:w="${word}" ${namespaces()}>${paragraph(drawing(inline().replace('id="1"', '')))}</w:${root}>`,
        });
        expect(() => doc.parts[kind === 'header' ? 'header' : 'footer']('h')).toThrowError(
            expect.objectContaining({
                code: kind === 'header' ? 'INVALID_HEADER' : 'INVALID_FOOTER',
                path: '/custom/h.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
    it.each(['missing', 'wrong', 'external', 'dangling'])(
        '图片关系异常 %s 同时影响单个和列表查询，重试不返回部分结果',
        (kind) => {
            const link = rel(
                'bad',
                relNs + (kind === 'wrong' ? '/chart' : '/image'),
                kind === 'external' ? 'https://example.org/a' : 'missing.png',
            );
            const doc = open(
                paragraph(alternate(drawing(inline(picture())), drawing(inline(picture('bad'))))),
                rel('im', `${relNs}/image`, 'a.png') + (kind === 'missing' ? '' : link),
                { 'custom/a.png': 'a' },
            );
            const expected = imageError(kind === 'dangling' ? '/custom/missing.png' : undefined);
            expect(() => doc.parts.embeddedImage(doc.rawPart, 'bad')).toThrowError(expected);
            for (let i = 0; i < 2; i++) expect(doc.parts.embeddedPictures).toThrowError(expected);
            expect(doc.parts.charts()).toEqual([]);
        },
    );
    for (const [load, ref, type, valid] of [
        ['charts', chartRef, `${relNs}/chart`, chart()],
        ['chartExs', exRef, chartExType, chartEx],
    ] as const) {
        it.each(['missing', 'wrong', 'external', 'dangling', 'structure', 'xml'])(
            `${load} 仅在访问时拒绝无效回退 %s`,
            (kind) => {
                const link = rel(
                    'bad',
                    kind === 'wrong' ? `${relNs}/image` : type,
                    kind === 'external' ? 'https://example.org/a' : 'bad.xml',
                );
                const doc = open(
                    paragraph(drawing(alternate(inline(ref('ok')), inline(ref('bad'))))),
                    rel('ok', type, 'ok.xml') + (kind === 'missing' ? '' : link),
                    {
                        'custom/ok.xml': valid,
                        ...(kind === 'dangling'
                            ? {}
                            : { 'custom/bad.xml': kind === 'xml' ? '<' : '<wrong/>' }),
                    },
                );
                expect(doc.diagnostics()).toEqual([]);
                expect(doc.parts.embeddedPictures()).toEqual([]);
                const expected =
                    kind === 'xml'
                        ? XmlError
                        : chartError(
                              ['dangling', 'structure'].includes(kind)
                                  ? '/custom/bad.xml'
                                  : undefined,
                          );
                for (let i = 0; i < 2; i++) expect(doc.parts[load]).toThrowError(expected);
            },
        );
        it(`${load} 解析失败后仅重试失败的 Part，成功后缓存数组`, () => {
            const doc = open(
                paragraph(drawing(inline(ref('a')) + inline(ref('b')))),
                rel('a', type, 'a.xml') + rel('b', type, 'b.xml'),
                { 'custom/a.xml': valid, 'custom/b.xml': valid },
            );
            const a = doc.rawPackage.part('/custom/a.xml');
            const b = doc.rawPackage.part('/custom/b.xml');
            if (!a || !b) throw new Error('缺少图表');
            const first = vi.spyOn(a, 'bytes');
            const second = vi.spyOn(b, 'bytes').mockReturnValueOnce(strToU8('<bad/>'));
            expect(doc.diagnostics()).toEqual([]);
            expect(first).not.toHaveBeenCalled();
            expect(doc.parts[load]).toThrowError(chartError(b.path));
            const result = doc.parts[load]();
            expect(result).toHaveLength(2);
            expect(doc.parts[load]()).toBe(result);
            expect(first).toHaveBeenCalledTimes(1);
            expect(second).toHaveBeenCalledTimes(2);
        });
    }
});

const cs = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const entries =
    'axisTitle categoryAxis chartArea dataLabel dataPoint dataPoint3D dataPointLine dataPointMarker dataPointWireframe dataTable downBar dropLine errorBar floor gridlineMajor gridlineMinor hiLoLine leaderLine legend plotArea plotArea3D seriesAxis seriesLine title trendline trendlineLabel upBar valueAxis wall'
        .split(' ')
        .map(
            (name) =>
                `<cs:${name}><cs:lnRef idx="0"/><cs:fillRef idx="1"/><cs:effectRef idx="2"/><cs:fontRef idx="minor"/></cs:${name}>`,
        )
        .join('');
const style = `<cs:chartStyle xmlns:cs="${cs}" id="12">${entries.replace('</cs:dataLabel>', '<cs:dataLabelCallout/></cs:dataLabel>')}</cs:chartStyle>`;
const colors = `<cs:colorStyle xmlns:cs="${cs}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle"><a:schemeClr val="accent1"/></cs:colorStyle>`;
function link(kind: string, target: string, year = 2011) {
    return rel(
        kind + year,
        `http://schemas.microsoft.com/office/${year}/relationships/${kind}`,
        target,
    );
}
function example(links = '', extended = '', extra: Record<string, string> = {}) {
    const doc = open(
        paragraph(drawing(inline(chartRef()) + inline(exRef()) + inline(chartRef()))),
        rel('ch', `${relNs}/chart`, '../charts/c.xml') + rel('ex', chartExType, '../charts/x.xml'),
        {
            'charts/c.xml': chart(),
            'charts/x.xml': chartEx,
            'charts/_rels/c.xml.rels': rels(links),
            'charts/_rels/x.xml.rels': rels(extended),
            'data/style.xml': style,
            'data/color.xml': colors,
            ...extra,
        },
    );
    const regular: ChartPart | undefined = doc.parts.charts()[0];
    const ex: ChartExPart | undefined = doc.parts.chartExs()[0];
    if (!regular || !ex) throw new Error('缺少图表');
    return { doc, regular, ex };
}

describe('图表的独立样式与配色', () => {
    it.each([2011, 2012])('两类图表通过 %i 关系共享实例，诊断按加载顺序和路径聚合', (year) => {
        const links =
            link('chartStyle', '../data/style.xml', year) +
            link('chartColorStyle', '../data/color.xml', year);
        const { doc, regular, ex } = example(links, links.replace('style.xml', 'STYLE.XML'), {
            'charts/c.xml': chart(false, '<dLbls><delete val="1"/><showVal val="1"/></dLbls>'),
        });
        expect(doc.diagnostics()).toMatchObject([
            { path: '/charts/c.xml', code: 'CONFLICTING_ELEMENTS' },
        ]);
        const palette = doc.parts.chartColorStyle(ex);
        expect(palette?.meth).toBe('cycle');
        expect(doc.parts.chartColorStyle(regular)).toBe(palette);
        const part = doc.parts.chartStyle(regular);
        expect(part?.id).toBe(12);
        expect(doc.parts.chartStyle(ex)).toBe(part);
        expect(doc.parts.chartStyle(regular)).toBe(part);
        expect(doc.diagnostics()).toMatchObject([
            { path: '/charts/c.xml' },
            { path: '/data/style.xml', code: 'UNEXPECTED_ELEMENT' },
        ]);
    });
    for (const kind of ['chartStyle', 'chartColorStyle'] as const) {
        it(`${kind} 缓存缺省并拒绝跨包或复制实例`, () => {
            const { doc, regular, ex } = example(link(kind, 'bad.xml', 2013));
            const spy = vi.spyOn(regular.rawPart, 'relationships');
            for (let i = 0; i < 2; i++) expect(doc.parts[kind](regular)).toBeUndefined();
            expect(spy).toHaveBeenCalledTimes(1);
            const other = example();
            for (const foreign of [other.regular, other.ex, { ...regular }, { ...ex }])
                expect(() => doc.parts[kind](foreign)).toThrowError(chartError(foreign.path));
        });
        it(`${kind} 解析失败后可重试，成功后复用实例`, () => {
            const target = kind === 'chartStyle' ? 'style.xml' : 'color.xml';
            const { doc, regular } = example(link(kind, `../data/${target}`));
            const raw = doc.rawPackage.part(`/data/${target}`);
            if (!raw) throw new Error('缺少图表关联部件');
            const spy = vi.spyOn(raw, 'bytes').mockReturnValueOnce(strToU8('<bad/>'));
            expect(() => doc.parts[kind](regular)).toThrowError(chartError(raw.path));
            expect(doc.diagnostics()).toEqual([]);
            const loaded = doc.parts[kind](regular);
            expect(loaded?.rawPart).toBe(raw);
            expect(doc.parts[kind](regular)).toBe(loaded);
            expect(spy).toHaveBeenCalledTimes(2);
        });

        it.each(['missing', 'duplicate', 'external', 'structure', 'xml'])(
            `${kind} 关系或内容错误 %s 未污染另一图表的缓存`,
            (failure) => {
                const links =
                    link(kind, failure === 'external' ? 'https://example.org/a' : 'bad.xml') +
                    (failure === 'duplicate' ? link(kind, 'b.xml', 2012) : '');
                const { doc, regular, ex } = example(
                    '',
                    links,
                    failure === 'missing'
                        ? {}
                        : { 'charts/bad.xml': failure === 'xml' ? '<' : '<wrong/>' },
                );
                const expected =
                    failure === 'xml'
                        ? XmlError
                        : chartError(
                              ['external', 'duplicate'].includes(failure)
                                  ? ex.path
                                  : '/charts/bad.xml',
                          );
                expect(doc.parts[kind](regular)).toBeUndefined();
                for (let i = 0; i < 2; i++)
                    expect(() => doc.parts[kind](ex)).toThrowError(expected);
                expect(doc.diagnostics()).toEqual([]);
            },
        );
    }
});
