import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPresentation } from '../../src/index.js';

it('三份 PowerPoint 原生样张的母版、34 个版式与主题共享同路径实例', () => {
    const types = new Set<string | undefined>();
    const fixtures = [
        ['presentation/empty-widescreen', 11],
        ['presentation/slides-and-size', 12],
        ['common-slide/shapes-and-background', 11],
    ] as const;
    for (const [file, count] of fixtures) {
        const pres = openPresentation(
            readFileSync(new URL(`../fixtures/powerpoint-native/${file}.pptx`, import.meta.url)),
        );
        const masters = pres.parts.slideMasters();
        expect(masters).toHaveLength(1);
        const [master] = masters;
        expect(master).toMatchObject({
            path: '/ppt/slideMasters/slideMaster1.xml',
            preserve: undefined,
            cSld: { bg: { type: 'bgRef', idx: 1001 } },
            clrMap: { bg1: 'lt1', tx1: 'dk1' },
        });
        expect(master?.sldLayoutIds.map((e) => e.id)).toEqual(
            Array.from({ length: count }, (_, i) => 2147483649 + i),
        );
        if (file === 'presentation/empty-widescreen') {
            expect(master?.txStyles).toMatchObject({
                titleStyle: {
                    lvl1pPr: {
                        bullet: { type: 'buNone' },
                        defRPr: { sz: 4400, latin: { typeface: '+mj-lt' } },
                    },
                },
                bodyStyle: {
                    lvl1pPr: {
                        marL: 228600,
                        indent: -228600,
                        bullet: { type: 'buChar', char: '•' },
                        defRPr: { sz: 2800 },
                    },
                },
                otherStyle: {
                    defPPr: { defRPr: { lang: 'zh-CN' } },
                    lvl9pPr: { defRPr: { sz: 1800 } },
                },
                extLst: [],
            });
        }
        expect(master?.xmlDocument().findFirst('txStyles')).toBeDefined();
        const theme = pres.parts.theme();
        expect(theme?.objectDefaults?.lnDef?.style).toMatchObject({
            lnRef: { idx: 2, color: { type: 'schemeClr', val: 'accent1' } },
            fillRef: { idx: 0 },
            effectRef: { idx: 1 },
            fontRef: { idx: 'minor' },
        });
        expect(theme?.path).toBe('/ppt/theme/theme1.xml');
        const layouts = pres.parts.slideLayouts();
        expect(layouts).toHaveLength(count);
        for (const layout of layouts) {
            types.add(layout.type);
            expect(layout.preserve).toBe(true);
            expect(layout.cSld.name).toMatch(/\S/);
            expect(layout.clrMapOvr).toEqual({ type: 'master' });
        }
        expect(layouts[0]?.cSld.name).toBe('标题幻灯片');
        const [handle] = pres.slideMasters();
        if (!handle) expect.fail('缺少母版');
        expect(handle.parts.slideMaster).toBe(master);
        expect(handle.name).toBeUndefined();
        expect(handle.preserve).toBe(false);
        expect(handle.parts.theme()).toBe(theme);
        expect(handle.shapes().map((s) => s.placeholder?.type)).toEqual([
            'title',
            'body',
            'dt',
            'ftr',
            'sldNum',
        ]);
        expect(handle.pictures()).toEqual([]);
        const all = pres.slideLayouts();
        expect(all).toHaveLength(count);
        expect(handle.layouts()).toHaveLength(count);
        all.forEach((layout, index) => {
            expect(layout).toBe(handle.layouts()[index]);
            expect(layout.master()).toBe(handle);
            expect(layout.parts.slideLayout).toBe(layouts[index]);
            expect(layout.name).toBe(layouts[index]?.cSld.name);
            expect(layout.type).toBe(layouts[index]?.type);
            expect(layout.preserve).toBe(true);
            expect(layout.shapes().length).toBeGreaterThan(0);
            expect(layout.pictures()).toEqual([]);
        });
        for (const slide of pres.slides()) {
            expect(all).toContain(slide.layout());
            expect(slide.layout()?.master()).toBe(handle);
            expect(layouts).toContain(slide.parts.slideLayout());
            expect(slide.parts.slideMaster()).toBe(master);
            expect(slide.parts.theme()).toBe(theme);
        }
    }
    expect(types).toEqual(
        new Set(
            'blank obj objTx picTx secHead title titleOnly twoObj twoTxTwoObj tx vertTitleAndTx vertTx'.split(
                ' ',
            ),
        ),
    );
});

it('原生表格样式保留默认标识、字体引用、内部边线与区域填充', () => {
    const pres = openPresentation(
        readFileSync(
            new URL(
                '../fixtures/powerpoint-native/common-slide/shapes-and-background.pptx',
                import.meta.url,
            ),
        ),
    );
    const styles = pres.parts.tableStyles();
    expect(styles?.def).toBe('{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}');
    expect(styles?.tblStyle).toHaveLength(1);
    expect(styles?.tblStyle[0]).toMatchObject({
        styleId: styles?.def,
        styleName: '中度样式 2 - 强调 1',
        wholeTbl: {
            tcTxStyle: { fontRef: { idx: 'minor' }, color: { val: 'dk1' } },
            tcStyle: {
                tcBdr: { insideH: { ln: { w: 12700 } } },
                fill: { color: { val: 'accent1' } },
            },
        },
    });
    expect(pres.parts.tableStyles()).toBe(styles);
});
