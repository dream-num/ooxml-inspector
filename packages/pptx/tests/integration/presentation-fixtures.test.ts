import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { FSection, drawingTextBodyToPlainText, openPresentation } from '../../src/index.js';

it('空白宽屏演示文稿保留默认语言与九级段落的左边距、字号和字体', () => {
    const file = new URL(
        '../fixtures/powerpoint-native/presentation/empty-widescreen.pptx',
        import.meta.url,
    );
    const pres = openPresentation(readFileSync(file));
    expect(pres.parts.presentation.defaultTextStyle).toMatchObject({
        defPPr: { defRPr: { lang: 'zh-CN' } },
        ...Object.fromEntries(
            Array.from({ length: 9 }, (_, i) => [
                `lvl${i + 1}pPr`,
                { marL: i * 457200, defRPr: { sz: 1800, latin: { typeface: '+mn-lt' } } },
            ]),
        ),
        extLst: [],
    });
});

it('原生窗口放映保留写入的页范围、画笔颜色与放映扩展', () => {
    const pres = openPresentation(
        readFileSync(
            new URL(
                '../fixtures/powerpoint-native/presentation/show-settings.pptx',
                import.meta.url,
            ),
        ),
    );
    expect(pres.parts.presentation.firstSlideNum).toBe(3);
    const props = pres.parts.presentationProperties();
    expect(props?.path).toBe('/ppt/presProps.xml');
    expect(props?.prnPr).toBeUndefined();
    expect(props?.showPr).toMatchObject({
        loop: true,
        showType: { type: 'browse', showScrollbar: undefined },
        slideList: { type: 'sldRg', st: 1, end: 2 },
        penClr: { type: 'srgbClr', val: '0C2238' },
    });
    expect(props?.showPr?.extLst).toMatchObject([
        { type: 'browseMode', showStatus: false },
        { type: 'laserClr', color: { type: 'srgbClr', val: 'FF0000' } },
        { type: 'showMediaCtrls', val: true },
    ]);
});

it('原生演示文稿属性并列保留图片设置与其他扩展', () => {
    const file = new URL(
        '../fixtures/powerpoint-native/presentation/slides-and-size.pptx',
        import.meta.url,
    );
    const props = openPresentation(readFileSync(file)).parts.presentationProperties();
    expect(props?.extLst).toMatchObject([
        { type: 'discardImageEditData', val: false },
        { type: 'defaultImageDpi', val: 32767 },
        { type: 'chartTrackingRefBased', val: true },
    ]);
});

it('原生文稿保留普通窗格、横纵缩放、原点和网格间距', () => {
    const file = new URL(
        '../fixtures/powerpoint-native/presentation/slides-and-size.pptx',
        import.meta.url,
    );
    const props = openPresentation(readFileSync(file)).parts.viewProperties();
    expect(props).toMatchObject({
        path: '/ppt/viewProps.xml',
        normalViewPr: { restoredLeft: { sz: 15611 }, restoredTop: { sz: 94643 } },
        slideViewPr: {
            cSldViewPr: {
                snapToGrid: false,
                guideLst: [],
                cViewPr: {
                    varScale: true,
                    scale: { sx: { n: '110', d: '100' }, sy: { n: '110', d: '100' } },
                    origin: { x: 808, y: 168 },
                },
            },
        },
        notesTextViewPr: { cViewPr: { origin: { x: 0, y: 0 } } },
        gridSpacing: { cx: 72008, cy: 72008 },
    });
});

it('原生参考线在演示文稿与视图中分别保留声明', () => {
    const pres = openPresentation(
        readFileSync(
            new URL(
                '../fixtures/powerpoint-native/presentation/slide-guides.pptx',
                import.meta.url,
            ),
        ),
    );
    const clr = { type: 'srgbClr', val: 'A4A3A4' };
    expect(pres.parts.presentation.extLst).toMatchObject([
        {
            type: 'sldGuideLst',
            guide: [
                { id: 1, orient: 'horz', pos: 2160, userDrawn: true, clr },
                { id: 2, orient: undefined, pos: 2880, userDrawn: true, clr },
            ],
        },
    ]);
    expect(pres.parts.viewProperties()?.slideViewPr?.cSldViewPr.guideLst).toEqual([
        { orient: 'horz', pos: 2160 },
        { orient: undefined, pos: 2880 },
    ]);
});

it('原生自定义放映保留第二页、第一页、第二页的顺序和零值标识', () => {
    const pres = openPresentation(
        readFileSync(
            new URL('../fixtures/powerpoint-native/presentation/custom-show.pptx', import.meta.url),
        ),
    );
    expect(pres.parts.presentation.sldIds.map((item) => item.rId)).toEqual(['rId2', 'rId3']);
    expect(pres.parts.presentation.custShowLst).toEqual([
        {
            name: 'Reverse',
            id: 0,
            sldLst: [{ rId: 'rId3' }, { rId: 'rId2' }, { rId: 'rId3' }],
            extLst: undefined,
        },
    ]);
    expect(pres.parts.presentationProperties()?.showPr?.slideList).toEqual({
        type: 'custShow',
        id: 0,
    });
});

it('原生分节按节区分两页的标识，不混入关系 ID', () => {
    const file = new URL(
        '../fixtures/powerpoint-native/presentation/sections.pptx',
        import.meta.url,
    );
    const pres = openPresentation(readFileSync(file));
    const model = pres.parts.presentation;
    const declarations = model.extLst.find((entry) => entry.type === 'sectionLst')?.section;
    expect(declarations).toEqual([
        {
            name: '默认节',
            id: '{585AB639-0869-EE42-94F0-29CEB58CDE57}',
            sldIdLst: [256],
            extLst: undefined,
        },
        {
            name: '无标题节',
            id: '{A7980ED3-AFA9-4B4C-9F2C-B8BF727FCD26}',
            sldIdLst: [257],
            extLst: undefined,
        },
    ]);
    expect(model.sldIds.map((entry) => entry.id)).toEqual([256, 257]);
    const sections = pres.sections();
    expect(sections).toHaveLength(2);
    for (const [index, section] of sections.entries()) {
        const declaration = declarations?.[index];
        expect(section).toBeInstanceOf(FSection);
        expect(section.partModel).toBe(declaration);
        expect(section.name).toBe(declaration?.name);
        expect(section.id).toBe(declaration?.id);
        expect(section.slideIds).toBe(declaration?.sldIdLst);
        const slides = section.slides();
        expect(slides.map((slide) => slide.slideId)).toEqual(section.slideIds);
        expect(slides[0]).toBe(pres.slideAt(index));
        expect(section.slides()).toBe(slides);
    }
    expect(pres.diagnostics()).toEqual([]);
});

it('读取现代批注作者并按需复用其 XML 快照', () => {
    const pres = openPresentation(
        readFileSync(new URL('../fixtures/synthetic/comments/thread.pptx', import.meta.url)),
    );
    const part = pres.parts.authors();
    if (!part) expect.fail('缺少作者列表');
    expect(part.path).toBe('/ppt/authors.xml');
    expect(part.authors).toEqual([
        {
            id: '{A0000000-0000-4000-8000-000000000001}',
            name: 'Fixture Author',
            initials: 'FA',
            userId: 'fixture-user',
            providerId: 'Fixture',
            extLst: undefined,
        },
    ]);
    expect(part.xmlDocument()).toBe(part.xmlDocument());
    expect(part.xmlDocument().source).toContain('Fixture Author');
    expect(pres.diagnostics()).toEqual([]);
});

it('按页读取批注、回复与原始作者引用', () => {
    const pres = openPresentation(
        readFileSync(new URL('../fixtures/synthetic/comments/thread.pptx', import.meta.url)),
    );
    const [first, second] = pres.slides();
    const parts = first?.parts.modernComments();
    expect(parts).toHaveLength(1);
    expect(second?.parts.modernComments()).toEqual([]);
    const cm = parts?.[0]?.comments[0];
    const reply = cm?.replyLst?.[0];
    if (!cm?.txBody || !reply?.txBody) expect.fail('缺少批注或回复正文');
    expect(drawingTextBodyToPlainText(cm.txBody)).toBe('Sample note 1');
    expect(drawingTextBodyToPlainText(reply.txBody)).toBe('Reply 1');
    expect(cm.authorId).toBe(pres.parts.authors()?.authors[0]?.id);
    expect(reply.authorId).toBe(cm.authorId);
    expect(cm.anchors).toEqual([
        {
            type: 'sldMkLst',
            monikers: [{ type: 'docMk' }, { type: 'sldMk', sldId: 256, cId: 1470278186 }],
        },
    ]);
    expect(cm.created).toBe('2026-12-19T19:02:22.894');
});

it('现代批注门面关联样张中的作者与回复，保留各自的原始声明', () => {
    const pres = openPresentation(
        readFileSync(new URL('../fixtures/synthetic/comments/thread.pptx', import.meta.url)),
    );
    const [first, second] = pres.slides();
    const comment = first?.modernComments()[0];
    const reply = comment?.replies[0];
    if (!comment || !reply) expect.fail('缺少批注或回复');
    const model = first?.parts.modernComments()[0]?.comments[0];
    expect(comment.partModel).toBe(model);
    expect(reply.partModel).toBe(model?.replyLst?.[0]);
    expect(comment.id).toBe(model?.id);
    expect(reply.id).toBe(reply.partModel.id);
    expect(comment.text).toBe('Sample note 1');
    expect(reply.text).toBe('Reply 1');
    expect(comment.author?.name).toBe('Fixture Author');
    expect(reply.author).toBe(comment.author);
    expect(pres.author(comment.authorId.toLowerCase())).toBe(comment.author);
    expect(first?.legacyComments()).toEqual([]);
    expect(second?.modernComments()).toEqual([]);
});
