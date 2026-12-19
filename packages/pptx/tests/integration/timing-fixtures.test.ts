import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPresentation } from '../../src/index.js';

it('原生按段落出现动画保留构建声明和时间节点原文', () => {
    const file = new URL(
        '../fixtures/powerpoint-native/timing/paragraph-build.pptx',
        import.meta.url,
    );
    const pres = openPresentation(readFileSync(file));
    const [first, second] = pres.slides();
    if (!first || !second) expect.fail('缺少两页原生样张');
    expect(first.parts.slide.timing).toBeUndefined();
    const slide = second.parts.slide;
    expect(slide.timing?.bldLst).toMatchObject([
        { type: 'bldP', spid: 2, grpId: 0, build: 'p', bldLvl: undefined },
    ]);
    expect(slide.xmlDocument().findFirst('tnLst')?.rawStr()).toContain('<p:spTgt spid="2">');
});
