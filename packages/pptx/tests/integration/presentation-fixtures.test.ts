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
