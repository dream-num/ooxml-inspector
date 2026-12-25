import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
} from '@ooxml-inspector/drawingml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { PptxError, openPresentation } from '../../../src/index.js';
import { canvas, contentTypes, requiredMaster, theme, xml } from '../layout-master.js';

function rel(id: string, kind: string, target: string, external = false) {
    return `<Relationship Id="${id}" Type="${OFFICE_REL_NS}/${kind}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
}
function deck(changes: Record<string, string> = {}, strict = false) {
    const doc = (root: string, body: string) => xml(root, body, '', strict);
    const layout = doc('sldLayout', canvas);
    const master = doc(
        'sldMaster',
        `${requiredMaster}<p:sldLayoutIdLst><p:sldLayoutId r:id="l"/></p:sldLayoutIdLst>`,
    );
    const files = {
        deck: doc(
            'presentation',
            '<p:sldMasterIdLst><p:sldMasterId r:id="b"/><p:sldMasterId r:id="a"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="s"/><p:sldId id="257" r:id="t"/></p:sldIdLst><p:notesSz cx="1" cy="1"/>',
        ),
        s: doc('sld', canvas),
        t: doc('sld', canvas),
        ma: master,
        mb: doc(
            'sldMaster',
            `${requiredMaster}<p:sldLayoutIdLst><p:sldLayoutId r:id="l"/><p:sldLayoutId r:id="z"/><p:sldLayoutId r:id="l"/></p:sldLayoutIdLst>`,
        ),
        la: layout,
        lb: layout,
        lz: layout,
        other: doc('viewPr', ''),
        custom: doc('presentationPr', ''),
        notes: doc('notes', canvas),
        ov: `<a:themeOverride xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}"/>`,
        ta: theme(strict),
        tb: theme(strict),
    };
    const relations = {
        deck:
            rel('s', 'slide', 's.xml') +
            rel('t', 'slide', 't.xml') +
            (changes.masterRefs ??
                rel('a', 'slideMaster', 'ma.xml') + rel('b', 'slideMaster', 'mb.xml')) +
            (changes.presentationTheme ?? rel('p', 'theme', 'ta.xml')) +
            (changes.tagsRel ?? '') +
            (changes.authorsRel ?? '') +
            (changes.viewRel ?? '') +
            (changes.propsRel ?? '') +
            (changes.tableStylesRel ?? '') +
            (changes.fontRels ?? ''),
        notes: changes.notesOverride ?? '',
        s:
            (changes.slideExtras ?? '') +
            (changes.slideLayout ?? rel('l', 'slideLayout', 'LA.XML')) +
            (changes.commentRel ?? ''),
        t: rel('l', 'slideLayout', 'lb.xml') + (changes.commentRel ?? ''),
        la:
            (changes.slideMaster ?? rel('m', 'slideMaster', 'MA.XML')) +
            (changes.layoutOverride ?? rel('o', 'themeOverride', 'absent.xml')),
        lb: rel('m', 'slideMaster', 'mb.xml'),
        ma:
            (changes.layoutRefs ?? rel('l', 'slideLayout', 'la.xml')) +
            (changes.masterTheme ?? rel('t', 'theme', 'TA.XML')),
        mb:
            rel('z', 'slideLayout', 'lz.xml') +
            rel('l', 'slideLayout', 'lb.xml') +
            rel('t', 'theme', 'tb.xml'),
    };
    function rels(body: string) {
        return strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${strict ? body.replaceAll(OFFICE_REL_NS, OFFICE_REL_STRICT_NS) : body}</Relationships>`,
        );
    }
    const zip: Record<string, Uint8Array> = {
        '[Content_Types].xml': contentTypes,
        '_rels/.rels': rels(rel('root', 'officeDocument', 'deck.xml')),
    };
    for (const [k, v] of Object.entries(files)) zip[`${k}.xml`] = strToU8(changes[k] ?? v);
    for (const [k, v] of Object.entries(relations)) zip[`_rels/${k}.xml.rels`] = rels(v);
    const pres = openPresentation(zipSync(zip));
    const [first, second] = pres.slides();
    if (!first || !second) expect.fail('缺少幻灯片');
    return { presentation: pres, pres: pres.parts, slide: first.parts, second: second.parts };
}
function retry(load: () => unknown, code: string) {
    const error =
        code === 'INVALID_THEME' || code === 'INVALID_DRAWING' ? DrawingMlError : PptxError;
    const run = vi.fn(load);
    for (let i = 0; i < 2; i++)
        expect(run).toThrow(expect.objectContaining({ name: error.name, code }));
    expect(run.mock.results[0]?.value).toBeInstanceOf(error);
    expect(run.mock.results[1]?.value).not.toBe(run.mock.results[0]?.value);
}

describe('版式、母版与主题关系', () => {
    it.each([true, false])(
        '按引用顺序保留重复项，跨入口按规范路径共享实例，Strict=%s',
        (strict) => {
            const { pres, slide, second, presentation } = deck({}, strict);
            const themeA = slide.theme();
            const masters = pres.slideMasters();
            const layouts = pres.slideLayouts();
            expect(masters.map((p) => p.path)).toEqual(['/mb.xml', '/ma.xml']);
            expect(layouts.map((p) => p.path)).toEqual([
                '/lb.xml',
                '/lz.xml',
                '/lb.xml',
                '/la.xml',
            ]);
            expect(layouts[0]).toBe(layouts[2]);
            expect(pres.slideMasters()).toBe(masters);
            expect(pres.slideLayouts()).toBe(layouts);
            expect(slide.slideLayout()).toBe(layouts[3]);
            expect(slide.slideMaster()).toBe(masters[1]);
            expect(slide.theme()).toBe(themeA);
            expect(themeA?.path).toBe('/ta.xml');
            expect(pres.theme()).toBe(themeA);
            expect(second.slideLayout()).toBe(layouts[0]);
            expect(second.slideMaster()).toBe(masters[0]);
            expect(second.theme()?.path).toBe('/tb.xml');
            expect(second.theme()).not.toBe(themeA);

            const handles = presentation.slideMasters();
            const all = presentation.slideLayouts();
            expect(presentation.slideMasters()).toBe(handles);
            expect(presentation.slideLayouts()).toBe(all);
            expect(handles.map((m) => m.path)).toEqual(['/mb.xml', '/ma.xml']);
            expect(all.map((l) => l.path)).toEqual(['/lb.xml', '/lz.xml', '/lb.xml', '/la.xml']);
            expect(all[0]).toBe(all[2]);
            expect(all[3]).toBe(presentation.slideAt(0)?.layout());
            expect(all[3]?.master()).toBe(handles[1]);
            expect(all[3]?.parts.slideMaster()).toBe(masters[1]);
            expect(all[1]?.master()).toBeUndefined();
            const master = handles[0];
            if (!master) expect.fail('缺少首个母版');
            expect(master.layouts()).toBe(master.layouts());
            expect(master.parts.slideLayouts()).toBe(master.parts.slideLayouts());
            expect(master.layouts()).toHaveLength(3);
            master.layouts().forEach((layout, index) => {
                expect(layout).toBe(all[index]);
                expect(master.parts.slideLayouts()[index]).toBe(layouts[index]);
            });
            expect(master.parts.theme()).toBe(second.theme());
        },
    );
    it.each(['slideLayout', 'slideMaster', 'masterTheme', 'presentationTheme'])(
        '缺少 %s 时缓存省略态，不回退到其他主题',
        (key) => {
            const { pres, slide } = deck({ [key]: '' });
            const owner =
                key === 'slideLayout'
                    ? slide.slide.rawPart
                    : key === 'slideMaster'
                      ? slide.slideLayout()?.rawPart
                      : key === 'masterTheme'
                        ? slide.slideMaster()?.rawPart
                        : pres.presentation.rawPart;
            if (!owner) expect.fail('缺少关系来源');
            const spy = vi.spyOn(owner, 'relationships');
            const load = key === 'presentationTheme' ? pres.theme : slide.theme;
            expect(load()).toBeUndefined();
            expect(load()).toBeUndefined();
            if (key === 'slideLayout') expect(slide.slideLayout()).toBeUndefined();
            if (key === 'slideLayout' || key === 'slideMaster')
                expect(slide.slideMaster()).toBeUndefined();
            expect(spy).toHaveBeenCalledTimes(1);
            spy.mockRestore();
        },
    );
    for (const [key, kind, code] of [
        ['slideLayout', 'slideLayout', 'INVALID_SLIDE_LAYOUT'],
        ['slideMaster', 'slideMaster', 'INVALID_SLIDE_MASTER'],
        ['masterTheme', 'theme', 'INVALID_THEME'],
        ['presentationTheme', 'theme', 'INVALID_THEME'],
    ] as const) {
        it.each([
            rel('x', kind, 'absent.xml'),
            rel('x', kind, 'https://example.org', true),
            rel('x', kind, 'la.xml') + rel('y', kind, 'la.xml'),
        ])(`${key} 目标缺失、外部或多条时可重试 #%#`, (body) => {
            const { pres, slide } = deck({ [key]: body });
            retry(key === 'presentationTheme' ? pres.theme : slide.theme, code);
            if (key === 'slideLayout') retry(slide.slideLayout, code);
            if (key === 'slideMaster' || key === 'slideLayout') retry(slide.slideMaster, code);
        });
    }
    for (const [key, id, kind, code] of [
        ['masterRefs', 'a', 'slideMaster', 'INVALID_SLIDE_MASTER'],
        ['layoutRefs', 'l', 'slideLayout', 'INVALID_SLIDE_LAYOUT'],
    ] as const) {
        it.each([
            '',
            rel(id, kind, 'absent.xml'),
            rel(id, kind, 'https://example.org', true),
            rel(id, 'image', 'la.xml'),
        ])(`${key} 引用缺失或无效时不缓存部分结果 #%#`, (body) => {
            const { pres, presentation } = deck({
                [key]: key === 'masterRefs' ? rel('b', kind, 'mb.xml') + body : body,
            });
            retry(() => presentation.slideLayouts(), code);
            if (key === 'masterRefs') retry(() => presentation.slideMasters(), code);
            else retry(() => presentation.slideMasters()[1]?.layouts(), code);
            retry(pres.slideLayouts, code);
            if (key === 'masterRefs') retry(pres.slideMasters, code);
        });
    }
    it.each([
        ['la', 'INVALID_SLIDE_LAYOUT'],
        ['ma', 'INVALID_SLIDE_MASTER'],
        ['ta', 'INVALID_THEME'],
    ] as const)('目标 %s 解析失败时跨入口重试', (key, code) => {
        const { pres, slide } = deck({ [key]: '<bad>' });
        retry(slide.theme, code);
        retry(
            key === 'ta' ? pres.theme : key === 'ma' ? pres.slideMasters : pres.slideLayouts,
            code,
        );
    });
});

describe('主 Part 关联的表格样式', () => {
    it.each([true, false])('按单条内部关系定位并缓存，strict=%s', (strict) => {
        const ns = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        const { pres } = deck(
            {
                tableStylesRel: rel('ts', 'tableStyles', 'TA.XML'),
                ta: `<tblStyleLst xmlns="${ns}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,
            },
            strict,
        );
        expect(pres.tableStyles()?.path).toBe('/ta.xml');
        expect(pres.tableStyles()).toBe(pres.tableStyles());
    });
    it('无关联时返回 undefined', () => {
        expect(deck().pres.tableStyles()).toBeUndefined();
    });
    it.each([
        rel('ts', 'tableStyles', 'ta.xml'),
        rel('ts', 'tableStyles', 'missing.xml'),
        rel('ts', 'tableStyles', 'https://example.org/styles.xml', true),
        rel('ts', 'tableStyles', 'ta.xml') + rel('ts2', 'tableStyles', 'tb.xml'),
    ])('错误延迟到访问，失败可重试 %#', (tableStylesRel) => {
        const { pres } = deck({ tableStylesRel });
        retry(pres.tableStyles, 'INVALID_DRAWING');
    });
});

describe('演示文稿属性关系', () => {
    it.each([true, false])('按关系查找并复用目标，Strict=%s', (strict) => {
        const { pres } = deck({ propsRel: rel('pr', 'presProps', 'CUSTOM.XML') }, strict);
        const props = pres.presentationProperties();
        expect(props?.path).toBe('/custom.xml');
        expect(pres.presentationProperties()).toBe(props);
    });
    it('没有关系时不按路径猜测', () => {
        expect(deck().pres.presentationProperties()).toBeUndefined();
    });
    it.each([
        rel('pr', 'presProps', 'absent.xml'),
        rel('pr', 'presProps', 'https://example.org/pr.xml', true),
        rel('pr', 'presProps', 'custom.xml') + rel('pr2', 'presProps', 'custom.xml'),
        rel('pr', 'presProps', 'ta.xml'),
    ])('访问时才报告关系或目标错误，失败后可重试 %#', (propsRel) => {
        retry(deck({ propsRel }).pres.presentationProperties, 'INVALID_PRESENTATION_PROPERTIES');
    });
});

describe('视图属性关系', () => {
    it.each([true, false])('按关系查找并复用视图属性，Strict=%s', (strict) => {
        const { pres } = deck({ viewRel: rel('v', 'viewProps', 'OTHER.XML') }, strict);
        const props = pres.viewProperties();
        expect(props?.path).toBe('/other.xml');
        expect(pres.viewProperties()).toBe(props);
    });
    it('没有关系时返回 undefined', () => {
        expect(deck().pres.viewProperties()).toBeUndefined();
    });
    it.each([
        rel('v', 'viewProps', 'missing.xml'),
        rel('v', 'viewProps', 'https://example.org/v.xml', true),
        rel('v', 'viewProps', 'other.xml') + rel('v2', 'viewProps', 'other.xml'),
        rel('v', 'viewProps', 'custom.xml'),
    ])('延迟报告视图关系或目标错误，失败可重试 %#', (viewRel) => {
        retry(deck({ viewRel }).pres.viewProperties, 'INVALID_VIEW_PROPERTIES');
    });
});

describe('现代批注作者关系', () => {
    const type = 'http://schemas.microsoft.com/office/2018/10/relationships/authors';
    const authorsRel = (target = 'OTHER.XML', external = false, id = 'u') =>
        rel(id, 'authors', target, external).replace(`${OFFICE_REL_NS}/authors`, type);
    const other =
        '<authorLst xmlns="http://schemas.microsoft.com/office/powerpoint/2018/8/main"><author id="{a0000000-0000-4000-8000-000000000001}" name="" userId="fixture" providerId="provider"/></authorLst>';
    it.each([true, false])('按微软关系 URI 定位、缓存并聚合作者诊断 strict=%s', (strict) => {
        const { pres, presentation } = deck({ authorsRel: authorsRel(), other }, strict);
        expect(presentation.diagnostics()).toEqual([]);
        const model = pres.authors();
        expect(model?.path).toBe('/other.xml');
        expect(pres.authors()).toBe(model);
        expect(presentation.diagnostics()).toMatchObject([
            { path: '/other.xml', code: 'INVALID_VALUE', element: 'author', attribute: 'id' },
        ]);
    });
    it('缺关系或仅有传统关系时不推测路径', () => {
        expect(deck().pres.authors()).toBeUndefined();
        expect(
            deck({
                authorsRel:
                    rel('u', 'commentAuthors', 'other.xml') + rel('v', 'authors', 'other.xml'),
            }).pres.authors(),
        ).toBeUndefined();
    });
    it.each([
        authorsRel('missing.xml'),
        authorsRel('https://example.org/a.xml', true),
        authorsRel() + authorsRel('other.xml', false, 'v'),
        authorsRel('custom.xml'),
    ])('延迟报告作者关系或目标错误，失败不缓存 %#', (value) => {
        retry(deck({ authorsRel: value, other }).pres.authors, 'INVALID_AUTHORS');
    });
});

describe('现代批注显式关系', () => {
    const ns = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main';
    const uri = '{6950BFC3-D8DA-4A85-94F7-54DA5524770B}';
    const ext = (payload: string) =>
        `<p:ext uri="${uri.toLowerCase()}" xmlns:c="${ns}" xmlns:rel="${OFFICE_REL_NS}">${payload}</p:ext>`;
    const ref = ext('<c:commentRel rel:id="m"/>');
    const source = (body: string, strict = false) =>
        xml('sld', `${canvas}<p:extLst mod="1">${body}</p:extLst>`, '', strict);
    const relation = (target = 'OTHER.XML', external = false) =>
        rel('m', 'comments', target, external).replace(
            OFFICE_REL_NS,
            'http://schemas.microsoft.com/office/2018/10/relationships',
        );
    const other = `<cmLst xmlns="${ns}"/>`;
    it.each([false, true])('按引用顺序保留重复目标，跨页共享缓存 strict=%s', (strict) => {
        const s = source(ref.repeat(2), strict);
        const { slide, second } = deck({ s, t: s, commentRel: relation(), other }, strict);
        expect(slide.slide.extLstMod).toBe(true);
        expect(slide.slide.extLst[0]).toEqual({
            type: 'commentRel',
            uri: uri.toLowerCase(),
            rId: 'm',
        });
        const parts = slide.modernComments();
        expect(parts).toHaveLength(2);
        expect(parts[0]?.path).toBe('/other.xml');
        expect(parts[0]).toBe(parts[1]);
        expect(parts).toBe(slide.modernComments());
        expect(parts[0]).toBe(second.modernComments()[0]);
    });
    it('不沿未引用的关系读取批注', () => {
        const { slide } = deck({ commentRel: relation() });
        expect(slide.modernComments()).toEqual([]);
    });
    it.each([
        '',
        relation('missing.xml'),
        relation('https://example.org/m.xml', true),
        rel('m', 'comments', 'other.xml'),
        relation('custom.xml'),
    ])('延迟报告目标错误，失败可重试 %#', (commentRel) => {
        const { slide } = deck({ s: source(ref), commentRel, other });
        retry(slide.modernComments, 'INVALID_MODERN_COMMENTS');
    });
    it.each([
        '',
        '<p:commentRel rel:id="m"/>',
        '<c:commentRel/>',
        '<c:commentRel rel:id=" "/>',
        '<c:commentRel rel:id="m"/>'.repeat(2),
        '<c:commentRel rel:id="m"><c:x/></c:commentRel>',
    ])('解析幻灯片时校验扩展载荷 %#', (body) => {
        expect(() => deck({ s: source(ext(body)) })).toThrow(
            expect.objectContaining({ code: 'INVALID_SLIDE' }),
        );
    });
});

describe('主题覆盖关系', () => {
    const target = rel('o', 'themeOverride', 'OV.XML');
    const notes = rel('n', 'notesSlide', 'notes.xml');
    it.each([false, true])('按声明来源读取并复用相同目标 strict=%s', (strict) => {
        const { slide, second, pres, presentation } = deck(
            { slideExtras: target + notes, layoutOverride: target, notesOverride: target },
            strict,
        );
        const base = slide.theme();
        const override = slide.themeOverride();
        expect(override?.path).toBe('/ov.xml');
        expect(slide.themeOverride()).toBe(override);
        expect(slide.slideLayoutThemeOverride()).toBe(override);
        expect(slide.notesSlideThemeOverride()).toBe(override);
        expect(presentation.slideAt(0)?.layout()?.parts.themeOverride()).toBe(override);
        expect(presentation.slideAt(0)?.notesSlide()?.parts.themeOverride()).toBe(override);
        expect(slide.theme()).toBe(base);
        expect(pres.theme()).toBe(base);
        expect(second.themeOverride()).toBeUndefined();
        expect(second.slideLayoutThemeOverride()).toBeUndefined();
        expect(second.notesSlideThemeOverride()).toBeUndefined();
    });
    it('三条路径不相互回退，也不需要存在母版', () => {
        const { slide } = deck({ slideExtras: notes, layoutOverride: target, slideMaster: '' });
        expect(slide.themeOverride()).toBeUndefined();
        expect(slide.notesSlideThemeOverride()).toBeUndefined();
        expect(slide.slideLayoutThemeOverride()?.path).toBe('/ov.xml');
        expect(slide.theme()).toBeUndefined();
        const standalone = deck({
            slideExtras: notes,
            notesOverride: target,
            slideLayout: '',
        }).slide;
        expect(standalone.themeOverride()).toBeUndefined();
        expect(standalone.slideLayoutThemeOverride()).toBeUndefined();
        expect(standalone.notesSlideThemeOverride()?.path).toBe('/ov.xml');
    });
    it.each([
        target + rel('other', 'themeOverride', 'ov.xml'),
        rel('o', 'themeOverride', 'absent.xml'),
        rel('o', 'themeOverride', 'https://example.org', true),
        rel('o', 'themeOverride', 'ta.xml'),
    ])('仅访问对应入口时拒绝非法关系或目标 %#', (slideExtras) => {
        const { slide } = deck({ slideExtras });
        expect(slide.theme()?.path).toBe('/ta.xml');
        retry(slide.themeOverride, 'INVALID_THEME');
        retry(slide.slideLayoutThemeOverride, 'INVALID_THEME');
        expect(slide.notesSlideThemeOverride()).toBeUndefined();
    });
});

describe('传统批注隐式关系', () => {
    const authorsRel = rel('classicAuthors', 'commentAuthors', 'other.xml');
    const commentRel = rel('classic', 'comments', 'custom.xml');
    it.each([true, false])('传统作者和批注独立于现代入口并按路径缓存 strict=%s', (strict) => {
        const { pres, slide, second } = deck(
            {
                authorsRel,
                commentRel,
                other: xml(
                    'cmAuthorLst',
                    '<p:cmAuthor id="1" name="A" initials="A" lastIdx="1" clrIdx="0"/>',
                    '',
                    strict,
                ),
                custom: xml(
                    'cmLst',
                    '<p:cm authorId="2" idx="0"><p:pos x="0" y="1"/><p:text>note</p:text></p:cm>',
                    '',
                    strict,
                ),
            },
            strict,
        );
        expect(pres.authors()).toBeUndefined();
        expect(slide.modernComments()).toEqual([]);
        const authors = pres.legacyCommentAuthors();
        expect(authors?.authors[0]?.name).toBe('A');
        expect(pres.legacyCommentAuthors()).toBe(authors);
        const comments = slide.legacyComments();
        expect(comments?.comments[0]).toMatchObject({ authorId: 2, idx: 0, text: 'note' });
        expect(slide.legacyComments()).toBe(comments);
        expect(second.legacyComments()).toBe(comments);
    });
    it('缺少关系时不推断路径', () => {
        const { pres, slide } = deck();
        expect(pres.legacyCommentAuthors()).toBeUndefined();
        expect(slide.legacyComments()).toBeUndefined();
    });
    it.each(['comments', 'commentAuthors'])(
        '%s 拒绝重复、外部、缺失目标或错误根并允许重试',
        (kind) => {
            const ref = rel('a1', kind, 'other.xml');
            for (const value of [
                ref + rel('a2', kind, 'custom.xml'),
                rel('a3', kind, 'https://example.org', true),
                rel('a4', kind, 'missing.xml'),
                ref,
            ]) {
                if (kind === 'comments')
                    retry(deck({ commentRel: value }).slide.legacyComments, 'INVALID_COMMENTS');
                else
                    retry(
                        deck({ authorsRel: value }).pres.legacyCommentAuthors,
                        'INVALID_COMMENT_AUTHORS',
                    );
            }
        },
    );
});

describe('嵌入字体关系', () => {
    function fonts(fontRels: string, strict = false) {
        const presentation = xml(
            'presentation',
            '<p:sldIdLst><p:sldId id="256" r:id="s"/><p:sldId id="257" r:id="t"/></p:sldIdLst><p:notesSz cx="1" cy="1"/><p:embeddedFontLst><p:embeddedFont><p:font typeface="A"/><p:bold r:id="f"/></p:embeddedFont><p:embeddedFont><p:font typeface="B"/><p:regular r:id="g"/><p:bold r:id="f"/><p:italic r:id="g"/><p:boldItalic r:id="f"/></p:embeddedFont></p:embeddedFontLst>',
            '',
            strict,
        );
        return deck({ deck: presentation, fontRels }, strict).pres;
    }
    const first = rel('f', 'font', 'other.xml');
    it.each([false, true])('按声明顺序保留重复目标，不解析字体内容 strict=%s', (strict) => {
        const pres = fonts(rel('g', 'font', 'custom.xml') + first, strict);
        const targets = pres.embeddedFonts();
        expect(targets.map((t) => t.path)).toEqual([
            '/other.xml',
            '/custom.xml',
            '/other.xml',
            '/custom.xml',
            '/other.xml',
        ]);
        expect(pres.embeddedFonts()).toBe(targets);
        expect(deck({ fontRels: first }).pres.embeddedFonts()).toEqual([]);
    });
    it.each([
        '',
        rel('g', 'font', 'absent.xml'),
        rel('g', 'image', 'other.xml'),
        rel('g', 'font', 'https://example.org', true),
    ])('仅在访问时校验目标，失败可重试 %#', (second) => {
        const pres = fonts(first + second);
        expect(pres.presentation.embeddedFontLst).toHaveLength(2);
        retry(pres.embeddedFonts, 'INVALID_PRESENTATION');
    });
});

describe('用户定义标签', () => {
    it.each([true, false])('区分同名关系并按目标复用，Strict=%s', (strict) => {
        const { pres, slide } = deck(
            {
                tagsRel: rel('u', 'tags', 'CUSTOM.XML'),
                slideExtras: rel('u', 'tags', 'other.xml') + rel('v', 'tags', 'custom.xml'),
                custom: xml(
                    'tagLst',
                    '<p:tag name=" x " val=""/><z:tag xmlns:z="urn:test"/><p:tag name=" x " val=" &amp; "/><p:tag name="" val="3"/>',
                    '',
                    strict,
                ),
                other: xml('tagLst', '', '', strict),
            },
            strict,
        );
        const tags = pres.tags(pres.presentation.rawPart, 'u');
        expect(tags.tags).toEqual([
            { name: ' x ', val: '' },
            { name: ' x ', val: ' & ' },
            { name: '', val: '3' },
        ]);
        expect(pres.tags(slide.slide.rawPart, 'u').tags).toEqual([]);
        expect(pres.tags(slide.slide.rawPart, 'v')).toBe(tags);
        retry(() => pres.tags(deck().pres.presentation.rawPart, 'u'), 'INVALID_TAGS');
    });
    it.each([
        '',
        rel('u', 'other', 'custom.xml'),
        rel('u', 'tags', 'missing.xml'),
        rel('u', 'tags', 'https://example.org/u', true),
    ])('访问时拒绝错误关系 %s', (tagsRel) => {
        const { pres } = deck({ tagsRel, custom: xml('tagLst', '') });
        retry(() => pres.tags(pres.presentation.rawPart, 'u'), 'INVALID_TAGS');
    });
    it.each([
        xml('tags', ''),
        '<tagLst/>',
        ...[
            '<p:tag val="x"/>',
            '<p:tag name="x"/>',
            '<p:no/>',
            '<a:no/>',
            '<p:tag name="" val=""><p:no/></p:tag>',
        ].map((body) => xml('tagLst', body)),
    ])('访问时拒绝非法标签 %s', (custom) => {
        const { pres } = deck({ tagsRel: rel('u', 'tags', 'custom.xml'), custom });
        retry(() => pres.tags(pres.presentation.rawPart, 'u'), 'INVALID_TAGS');
    });
});

describe('按声明来源定位嵌入图片', () => {
    it.each([true, false])('母版与版式的相同 ID 互相独立，Strict=%s', (strict) => {
        const { pres, slide, presentation } = deck(
            {
                masterTheme: rel('img', 'image', 'CUSTOM.XML'),
                layoutOverride:
                    rel('img', 'image', 'other.xml') + rel('also', 'image', 'custom.xml'),
                custom: 'not xml',
                other: 'not xml',
            },
            strict,
        );
        const master = slide.slideMaster();
        const layout = slide.slideLayout();
        if (!master || !layout) expect.fail('缺少母版或版式');
        const image = pres.embeddedImage(master.rawPart, 'img');
        expect(image.path).toBe('/custom.xml');
        expect(pres.embeddedImage(layout.rawPart, 'img')).toBe(
            presentation.rawPackage.part('/other.xml'),
        );
        expect(pres.embeddedImage(layout.rawPart, 'also')).toBe(image);
        const foreign = deck({ slideExtras: rel('img', 'image', 'custom.xml') }).slide.slide
            .rawPart;
        retry(() => pres.embeddedImage(foreign, 'img'), 'INVALID_IMAGE');
    });
    it.each([
        ['', '/s.xml'],
        [rel('x', 'tags', 'custom.xml'), '/s.xml'],
        [rel('x', 'image', 'https://example.org/test', true), '/s.xml'],
        [rel('x', 'image', 'missing.png'), '/missing.png'],
    ])('访问时拒绝无效目标 %#', (slideExtras, path) => {
        const { pres, slide } = deck({ slideExtras });
        expect(() => pres.embeddedImage(slide.slide.rawPart, 'x')).toThrowError(
            expect.objectContaining({ code: 'INVALID_IMAGE', path }),
        );
    });
});
