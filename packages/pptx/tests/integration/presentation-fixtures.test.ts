import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPresentation } from '../../src/index.js';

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
    expect(props?.showPr?.extLst[0]?.node.children()[0]?.name).toBe('browseMode');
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
        { type: 'unknown' },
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
