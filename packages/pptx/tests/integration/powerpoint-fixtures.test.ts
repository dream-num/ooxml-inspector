import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openPresentation } from '../../src/index.js';

function loadFixture(relativePath: string): Uint8Array {
    return readFileSync(new URL(`../fixtures/${relativePath}`, import.meta.url));
}

describe('PowerPoint native fixtures: presentation.xml', () => {
    it('reads empty 0-slide widescreen presentation', () => {
        const pres = openPresentation(
            loadFixture('powerpoint-native/presentation/empty-widescreen.pptx'),
        );

        expect(pres.rawPart.path).toBe('/ppt/presentation.xml');
        expect(pres.slideCount).toBe(0);
        expect(pres.slideEntries).toEqual([]);
        expect(pres.slides()).toEqual([]);
        expect(pres.slideAt(0)).toBeUndefined();
        expect(pres.slideById(256)).toBeUndefined();
        expect(pres.firstSlideNum).toBe(1);
        expect(pres.parts.presentation.firstSlideNum).toBeUndefined();
        expect(pres.slideSize).toEqual({ cx: 12192000, cy: 6858000, type: undefined });
        expect(pres.notesSize).toEqual({ cx: 6858000, cy: 9144000 });
        expect(pres.parts.presentation.saveSubsetFonts).toBe(true);
        expect(pres.parts.presentation.autoCompressPictures).toBe(false);
        expect(pres.parts.presentation.sldMasterIds).toEqual([
            { id: 2147483648, rId: 'rId1', extLst: [] },
        ]);
        expect(pres.parts.coreProperties()?.creator).toBe('fixture');
        expect(pres.xmlDocument().findFirst('defaultTextStyle')).toBeDefined();
    });

    it('reads 2-slide 4:3 presentation with custom firstSlideNum', () => {
        const pres = openPresentation(
            loadFixture('powerpoint-native/presentation/slides-and-size.pptx'),
        );

        expect(pres.slideCount).toBe(2);
        expect(pres.slideEntries).toEqual([
            { index: 0, id: 256, rId: 'rId2' },
            { index: 1, id: 257, rId: 'rId3' },
        ]);
        expect(pres.firstSlideNum).toBe(3);
        expect(pres.parts.presentation.firstSlideNum).toBe(3);
        expect(pres.slideSize).toEqual({ cx: 9144000, cy: 6858000, type: 'screen4x3' });
        expect(pres.notesSize).toEqual({ cx: 6858000, cy: 9144000 });
        expect(pres.parts.coreProperties()?.creator).toBe('fixture');
        const slides = pres.slides();
        expect(slides.map((s) => s.slideId)).toEqual([256, 257]);
        for (const slide of slides) {
            expect(pres.slideAt(slide.index)).toBe(slide);
            expect(pres.slideById(slide.slideId)).toBe(slide);
            expect(slide.parts.slide).toMatchObject({
                show: undefined,
                showMasterSp: undefined,
                showMasterPhAnim: undefined,
                clrMapOvr: { type: 'master' },
                extLst: [],
                extLstMod: undefined,
            });
            expect(slide.parts.slide.cSld.spTree.children.length).toBeGreaterThan(0);
            expect(slide.xmlDocument()).toBe(slide.parts.slide.xmlDocument());
            expect(slide.xmlDocument().root.name).toBe('sld');
        }
    });

    it('通过幻灯片入口检查形状、背景与表格 XML', () => {
        const pres = openPresentation(
            loadFixture('powerpoint-native/common-slide/shapes-and-background.pptx'),
        );
        const [first, second] = pres.slides();
        if (!first || !second) expect.fail('缺少幻灯片');
        expect(pres.slideAt(0)).toBe(first);
        expect(pres.slideById(second.slideId)).toBe(second);
        expect(first.parts.slide.cSld.spTree.children.map((o) => o.type)).toEqual([
            'sp',
            'sp',
            'sp',
            'cxnSp',
        ]);
        expect(second.parts.slide.cSld.bg).toMatchObject({
            type: 'bgPr',
            fill: { type: 'solidFill', color: { val: 'F0F8FF' } },
        });
        expect(second.parts.charts()).toEqual([]);
        expect(second.xmlDocument().findFirst('tbl')).toBeDefined();
    });
});

it('原生切换保留两条兼容分支、自动换页与直接擦除', () => {
    const pres = openPresentation(loadFixture('powerpoint-native/transition/fade-and-wipe.pptx'));
    const fade = {
        spd: 'slow',
        advClick: false,
        advTm: 3500,
        effect: { type: 'fade', thruBlk: true },
    };
    expect(pres.slideAt(0)?.parts.slide.transition).toMatchObject({
        type: 'alternateContent',
        choices: [
            {
                requires: 'p14',
                requiresNamespaces: ['http://schemas.microsoft.com/office/powerpoint/2010/main'],
                transition: { ...fade, dur: '1250' },
            },
        ],
        fallback: { transition: { ...fade, dur: undefined } },
    });
    expect(pres.slideAt(1)?.parts.slide.transition).toMatchObject({
        type: 'transition',
        spd: 'med',
        effect: { type: 'wipe', dir: undefined },
        advClick: undefined,
        advTm: undefined,
    });
});

describe('PowerPoint 原生文档属性', () => {
    it('保留自定义放映的本地化分组、标题和空公司名', () => {
        const pres = openPresentation(
            loadFixture('powerpoint-native/presentation/custom-show.pptx'),
        );
        const app = pres.parts.extendedProperties();
        expect(app).toMatchObject({
            path: '/docProps/app.xml',
            Application: 'Microsoft Macintosh PowerPoint',
            AppVersion: '16.0000',
            PresentationFormat: '全屏显示(4:3)',
            TotalTime: 1,
            Words: 6,
            Paragraphs: 3,
            Slides: 2,
            Notes: 0,
            HiddenSlides: 0,
            MMClips: 0,
            Company: '',
            Manager: undefined,
            Template: undefined,
            ScaleCrop: false,
            LinksUpToDate: false,
            SharedDoc: false,
            HyperlinksChanged: false,
            HeadingPairs: {
                baseType: 'variant',
                size: 8,
                items: ['已用的字体', 3, '主题', 1, '幻灯片标题', 2, '自定义放映', 1].map(
                    (value) => ({
                        type: 'variant',
                        value: { type: typeof value === 'string' ? 'lpstr' : 'i4', value },
                    }),
                ),
            },
            TitlesOfParts: {
                baseType: 'lpstr',
                size: 7,
                items: [
                    '等线',
                    '等线 Light',
                    'Arial',
                    'Office 主题\u200b\u200b',
                    'Hello OOXML',
                    'Second Slide',
                    'Reverse',
                ].map((value) => ({ type: 'lpstr', value })),
            },
        });
        expect(pres.parts.extendedProperties()).toBe(app);
        expect(pres.parts.customProperties()).toBeUndefined();
    });
});
