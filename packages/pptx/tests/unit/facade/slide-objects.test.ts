import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { XmlDocument } from '@ooxml-inspector/xml';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
    PRESENTATION_STRICT_NS,
} from '../../../src/common/namespace.js';
import { PptxError } from '../../../src/errors.js';
import {
    chartEx,
    chartExRel,
    deck,
    frame,
    graphicFrame,
    group,
    nv,
    rel,
    slide,
} from './slide-deck.js';

function shape(paragraphs?: string) {
    const body = paragraphs === undefined ? '' : `<p:txBody><a:bodyPr/>${paragraphs}</p:txBody>`;
    return `<p:sp>${nv('Sp')}<p:spPr/>${body}</p:sp>`;
}
function picture(attrs?: string) {
    const blip = attrs === undefined ? '' : `<a:blip ${attrs}/>`;
    return `<p:pic>${nv('Pic')}<p:blipFill>${blip}</p:blipFill><p:spPr><a:xfrm/></p:spPr></p:pic>`;
}
function content(id: string) {
    return `<p:contentPart r:id="${id}"/>`;
}
function firstPage(objects: string, relationships = '', strict = false) {
    const page = deck({ first: slide(objects, strict), chartRel: relationships }).slideAt(0);
    if (!page) expect.fail('缺少第一页');
    return page;
}
function expectRetry(read: () => unknown, chart = false) {
    function failure() {
        try {
            read();
        } catch (error) {
            expect(error).toBeInstanceOf(chart ? DrawingMlError : PptxError);
            expect(error).toMatchObject({ code: chart ? 'INVALID_CHART' : 'INVALID_SLIDE' });
            return error;
        }
        expect.fail('应在解引用时抛错');
    }
    expect(failure()).not.toBe(failure());
}
afterEach(() => {
    vi.restoreAllMocks();
});

describe('幻灯片画布门面', () => {
    it('从默认或指定页码开始，隐藏页仍占号', () => {
        expect(
            deck()
                .slides()
                .map((s) => [s.slideNumber, s.hidden]),
        ).toEqual([
            [1, false],
            [2, false],
        ]);
        const pres = deck({
            firstSlideNum: 3,
            first: slide('', false, 'show="0"'),
            second: slide('', false, 'show="true"'),
        });
        expect(pres.slides().map((s) => [s.slideNumber, s.hidden])).toEqual([
            [3, true],
            [4, false],
        ]);
        expect(deck({ second: slide('', false, 'show="false"') }).slideAt(1)?.hidden).toBe(true);
    });

    it('六类对象保留声明引用、变换、占位符与默认值', () => {
        const textBox = `<p:sp><p:nvSpPr><p:cNvPr id="7" name="box" hidden="1"/><p:cNvSpPr txBox="true"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm/></p:spPr></p:sp>`;
        const connector = `<p:cxnSp>${nv('CxnSp')}<p:spPr><a:xfrm/></p:spPr></p:cxnSp>`;
        const grp = `<p:grpSp>${nv('GrpSp')}<p:grpSpPr><a:xfrm/></p:grpSpPr></p:grpSp>`;
        const page = firstPage(textBox + picture() + connector + grp + frame('a') + content('x'));
        const objects = page.objects();
        expect(objects.map((o) => o.kind)).toEqual([
            'shape',
            'picture',
            'connector',
            'group',
            'graphicFrame',
            'contentPart',
        ]);
        objects.forEach((o, i) => {
            expect(o.partModel).toBe(page.parts.slide.cSld.spTree.children[i]);
            if (o.kind === 'contentPart') {
                expect(o.rId).toBe('x');
                return;
            }
            const model = o.partModel;
            expect(o.id).toBe(model.cNvPr.id);
            expect(o.name).toBe(model.cNvPr.name);
            expect(o.hidden).toBe(i === 0);
            expect(o.placeholder).toBe(model.nvPr.ph);
            expect(o.transform).toBeDefined();
            expect(o.transform).toBe(
                model.type === 'grpSp'
                    ? model.grpSpPr.xfrm
                    : model.type === 'graphicFrame'
                      ? model.xfrm
                      : model.spPr.xfrm,
            );
        });
        expect(page.shapes()[0]).toMatchObject({
            id: 7,
            name: 'box',
            isTextBox: true,
            placeholder: { type: 'title' },
        });
        expect(objects[4]).toMatchObject({ graphicUri: 'data' });
    });

    it('区分无文本、空段落和换行', () => {
        const page = firstPage(
            shape() +
                shape('<a:p/>') +
                shape(
                    '<a:p><a:r><a:t>A</a:t></a:r><a:br/><a:r><a:t>B</a:t></a:r></a:p><a:p><a:r><a:t>C</a:t></a:r></a:p>',
                ),
        );
        expect(page.shapes().map((s) => s.text())).toEqual([undefined, '', 'A\nB\nC']);
        expect(page.shapes()[0]?.isTextBox).toBe(false);
        expect(page.shapes()[0]?.transform).toBeUndefined();
    });

    it.each([false, true])('按幻灯片根变体选择首个全部支持的 Choice（strict=%s）', (strict) => {
        const other = strict ? PRESENTATION_NS : PRESENTATION_STRICT_NS;
        const objects = `<mc:AlternateContent xmlns:other="${other}" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
            <mc:Choice Requires="other">${content('other')}</mc:Choice>
            <mc:Choice Requires="p p14">${content('partial')}</mc:Choice>
            <mc:Choice Requires="p a c r">${content('first')}${content('next')}</mc:Choice>
            <mc:Choice Requires="p">${content('last')}</mc:Choice>
            <mc:Fallback>${content('fallback')}</mc:Fallback>
        </mc:AlternateContent>`;
        expect(firstPage(objects, '', strict).objects()).toMatchObject([
            { rId: 'first' },
            { rId: 'next' },
        ]);
    });

    describe.each([false, true])('扩展图表兼容分支（strict=%s）', (strict) => {
        it.each([
            ['cx', '2014'],
            ['cx1', '2015/9/8'],
            ['cx2', '2015/10/21'],
            ['renamed', '2015/10/21'],
            ['cxA', '2016/5/10'],
            ['cxB', '2016/5/13'],
        ])('按 %s 绑定的 %s 命名空间选择分支并解引用 2014 载荷', (prefix, date) => {
            const uri = `http://schemas.microsoft.com/office/drawing/${date}/chartex`;
            const page = firstPage(
                `<mc:AlternateContent>
                    <mc:Choice xmlns:${prefix}="${uri}" Requires="${prefix}">${frame('ex', 'cx')}</mc:Choice>
                    <mc:Fallback>${shape()}</mc:Fallback>
                </mc:AlternateContent>`,
                chartExRel('ex', '../ex.xml'),
                strict,
            );
            const [selected] = page.objects();
            if (selected?.kind !== 'graphicFrame') expect.fail('缺少扩展图表');
            expect(selected.chart()).toBeUndefined();
            expect(selected.chartEx()?.path).toBe('/ex.xml');
            expect(selected.chartEx()).toBe(page.parts.chartExs()[0]);
        });

        it('跳过未知和仅部分支持的 Choice，回退后仍可读取全部分支', () => {
            const uri = 'http://schemas.microsoft.com/office/drawing/2016/5/13/chartex';
            const objects = `<mc:AlternateContent xmlns:cx2="urn:unknown" xmlns:cxB="${uri}">
                <mc:Choice Requires="cx2">${frame('ex', 'cx')}</mc:Choice>
                <mc:Choice Requires="cxB cx2">${frame('ex', 'cx')}</mc:Choice>
                <mc:Fallback>${frame('fallback', 'cx')}</mc:Fallback>
            </mc:AlternateContent>`;
            const page = deck({
                first: slide(objects, strict),
                chartRel: chartExRel('ex', '../ex.xml') + chartExRel('fallback', '../b.xml'),
                chartB: chartEx,
            }).slideAt(0);
            if (!page) expect.fail('缺少第一页');
            const [selected] = page.objects();
            if (selected?.kind !== 'graphicFrame') expect.fail('缺少回退图表');
            expect(selected.chartEx()?.path).toBe('/b.xml');
            expect(page.parts.slide.cSld.spTree.children).toMatchObject([
                {
                    type: 'alternateContent',
                    choices: [
                        { requires: 'cx2', requiresNamespaces: ['urn:unknown'] },
                        { requires: 'cxB cx2', requiresNamespaces: [uri, 'urn:unknown'] },
                    ],
                    fallback: { objects: [selected.partModel] },
                },
            ]);
            expect(page.parts.chartExs().map((chart) => chart.path)).toEqual([
                '/ex.xml',
                '/ex.xml',
                '/b.xml',
            ]);
        });
    });

    it.each(['2015/10/21', '2016/5/10', '2016/5/13'])(
        '仅用 %s 命名空间选择分支，不将其中的 chart 识别为扩展图表载荷',
        (date) => {
            const page = firstPage(`<mc:AlternateContent>
                <mc:Choice xmlns:ext="http://schemas.microsoft.com/office/drawing/${date}/chartex" Requires="ext">
                    ${frame('ignored', 'ext')}
                </mc:Choice>
            </mc:AlternateContent>`);
            const [selected] = page.objects();
            if (selected?.kind !== 'graphicFrame') expect.fail('缺少图形框架');
            expect(selected.chartEx()).toBeUndefined();
            expect(page.parts.chartExs()).toEqual([]);
        },
    );

    it('扩展图表分支同时要求未知命名空间时回退', () => {
        const page = firstPage(`<mc:AlternateContent xmlns:unknown="http://example.com/unknown">
            <mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1 unknown">${frame('bad', 'cx')}</mc:Choice>
            <mc:Fallback>${shape()}</mc:Fallback>
        </mc:AlternateContent>`);
        expect(page.objects()).toMatchObject([{ kind: 'shape' }]);
        expectRetry(() => page.parts.chartExs(), true);
    });

    it('递归展开命中和回退分支，保留组合层级与顶层投影缓存，不建树或访问关系', () => {
        const parse = vi.spyOn(XmlDocument, 'parseBytes');
        const inner = `<mc:AlternateContent xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14">${content('skip')}</mc:Choice><mc:Fallback>${picture('r:embed="broken"')}</mc:Fallback></mc:AlternateContent>`;
        const nested = `<p:grpSp>${group}${shape()}<p:grpSp>${group}${inner}</p:grpSp></p:grpSp>`;
        const objects = `${shape()}<mc:AlternateContent xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
            <mc:Choice Requires="p14">${content('skip')}</mc:Choice>
            <mc:Fallback><mc:AlternateContent><mc:Choice Requires="a">${inner}${nested}</mc:Choice></mc:AlternateContent></mc:Fallback>
        </mc:AlternateContent><mc:AlternateContent><mc:Choice xmlns:u="http://example.com/unknown" Requires="u">${shape()}</mc:Choice></mc:AlternateContent>${frame('bad')}${content('bad')}`;
        const page = firstPage(objects);
        const lookup = vi.spyOn(page.rawPart, 'relationship');
        const bytes = vi.spyOn(page.rawPart, 'bytes');
        const all = page.objects();
        expect(page.objects()).toBe(all);
        expect(all.map((o) => o.kind)).toEqual([
            'shape',
            'picture',
            'group',
            'graphicFrame',
            'contentPart',
        ]);
        expect(page.shapes()).toBe(page.shapes());
        expect(page.pictures()).toBe(page.pictures());
        expect(page.shapes()).toHaveLength(1);
        expect(page.pictures()).toHaveLength(1);
        expect(page.shapes()[0]).toBe(all[0]);
        expect(page.pictures()[0]).toBe(all[1]);
        const outer = all[2];
        if (outer?.kind !== 'group') expect.fail('缺少组合');
        expect(outer.children()).toBe(outer.children());
        expect(outer.children().map((o) => o.kind)).toEqual(['shape', 'group']);
        const child = outer.children()[1];
        if (child?.kind !== 'group') expect.fail('缺少嵌套组合');
        expect(child.children().map((o) => o.kind)).toEqual(['picture']);
        expect(lookup).not.toHaveBeenCalled();
        expect(bytes).not.toHaveBeenCalled();
        expect(parse).not.toHaveBeenCalled();
    });

    it('未命中分支的损坏引用只影响全分支图表收集', () => {
        const page = firstPage(
            `<mc:AlternateContent><mc:Choice xmlns:u="http://example.com/unknown" Requires="u">${picture('r:embed="bad"')}${frame('bad')}</mc:Choice><mc:Fallback>${frame('a')}</mc:Fallback></mc:AlternateContent>`,
        );
        const [selected] = page.objects();
        if (selected?.kind !== 'graphicFrame') expect.fail('缺少图表');
        expect(selected.chart()?.path).toBe('/a.xml');
        expectRetry(() => page.parts.charts(), true);
    });
});

describe('画布关系按需解引用', () => {
    it.each([false, true])('图片支持内嵌、外链与内部路径（strict=%s）', (strict) => {
        const url = 'https://example.org/image.png?q=1';
        const rels =
            rel('img', 'image', '../b.xml', false, strict ? OFFICE_REL_STRICT_NS : undefined) +
            rel('url', 'image', url, true);
        const page = firstPage(
            picture() + picture('r:embed="img" r:link="url"') + picture('r:link="img"'),
            rels,
            strict,
        );
        const [empty, both, link] = page.pictures();
        if (!empty || !both || !link) expect.fail('缺少图片');
        expect(empty.imagePart()).toBeUndefined();
        expect(empty.imageLink()).toBeUndefined();
        expect(both.imagePart()?.path).toBe('/b.xml');
        expect(both.imageLink()).toBe(url);
        expect(link.imagePart()).toBeUndefined();
        expect(link.imageLink()).toBe('/b.xml');
    });
    it.each(['', rel('img', 'chart', '../a.xml')])('图片引用缺失或类型错误 #%#', (rels) => {
        const [pic] = firstPage(picture('r:embed="img" r:link="img"'), rels).pictures();
        if (!pic) expect.fail('缺少图片');
        expectRetry(() => pic.imagePart());
        expectRetry(() => pic.imageLink());
    });
    it.each([
        rel('img', 'image', 'https://example.org/img', true),
        rel('img', 'image', 'missing.xml'),
    ])('内嵌图片拒绝外部或缺失目标 #%#', (rels) => {
        const [pic] = firstPage(picture('r:embed="img"'), rels).pictures();
        if (!pic) expect.fail('缺少图片');
        expectRetry(() => pic.imagePart());
    });
    it('标准图表与表格不解引用扩展图表', () => {
        const page = firstPage(frame('a') + graphicFrame('<a:tbl><a:tblGrid/></a:tbl>'));
        const [standard, table] = page.objects();
        if (standard?.kind !== 'graphicFrame' || table?.kind !== 'graphicFrame')
            expect.fail('缺少框架');
        expect(standard.chart()).toBe(page.parts.charts()[0]);
        expect(standard.chartEx()).toBeUndefined();
        expect(table.chart()).toBeUndefined();
        expect(table.chartEx()).toBeUndefined();
    });
    it.each([
        '',
        rel('b', 'chart', 'https://example.org/c', true),
        rel('b', 'image', '../b.xml'),
        rel('b', 'chart', 'missing.xml'),
    ])('标准图表拒绝无效引用 #%#', (rels) => {
        const [obj] = firstPage(frame('b'), rels).objects();
        if (obj?.kind !== 'graphicFrame') expect.fail('缺少框架');
        expectRetry(() => obj.chart(), true);
    });
    it('内容部件允许任意内部关系类型', () => {
        const [obj] = firstPage(content('x'), rel('x', 'custom', '../b.xml')).objects();
        if (obj?.kind !== 'contentPart') expect.fail('缺少内容部件');
        expect(obj.targetPart().path).toBe('/b.xml');
    });
    it.each([
        '',
        rel('x', 'custom', 'https://example.org/x', true),
        rel('x', 'custom', 'missing.xml'),
    ])('内容部件拒绝无效引用 #%#', (rels) => {
        const [obj] = firstPage(content('x'), rels).objects();
        if (obj?.kind !== 'contentPart') expect.fail('缺少内容部件');
        expectRetry(() => obj.targetPart());
    });
});
