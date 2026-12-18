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
        expect(master?.xmlDocument().findFirst('txStyles')).toBeDefined();
        const theme = pres.parts.theme();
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
        for (const slide of pres.slides()) {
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
