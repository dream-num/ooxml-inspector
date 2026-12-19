import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { type SlideTimeNode, openPresentation } from '../../src/index.js';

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
    const root = slide.timing?.tnLst?.[0];
    if (root?.type !== 'par') expect.fail('缺少并行根节点');
    expect(root.cTn).toMatchObject({ id: 1, nodeType: 'tmRoot', dur: 'indefinite' });
    const seq = root.cTn.childTnLst?.[0];
    if (seq?.type !== 'seq') expect.fail('缺少主序列');
    expect(seq.nextCondLst).toMatchObject([
        { evt: 'onNext', delay: 0, trigger: { type: 'tgtEl', target: { type: 'sldTgt' } } },
    ]);
    let parent = seq.cTn;
    for (const id of [3, 4, 5]) {
        const child = parent.childTnLst?.[0];
        if (child?.type !== 'par') expect.fail('缺少并行节点');
        parent = child.cTn;
        expect(parent.id).toBe(id);
    }
    expect(parent).toMatchObject({
        nodeType: 'clickEffect',
        grpId: 0,
        presetClass: 'entr',
        childTnLst: [
            {
                type: 'set',
                cBhvr: {
                    cTn: { id: 6, dur: 1, fill: 'hold' },
                    tgtEl: {
                        type: 'spTgt',
                        spid: 2,
                        target: { type: 'txEl', range: { type: 'pRg', st: 0, end: 0 } },
                    },
                    attrNameLst: ['style.visibility'],
                },
            },
        ],
    });
    expect(slide.xmlDocument().findFirst('tnLst')?.rawStr()).toContain('<p:spTgt spid="2">');
});

it('原生飞入动画保留可见性设置和水平、垂直关键帧的字符串表达式', () => {
    const file = new URL('../fixtures/powerpoint-native/timing/fly-in.pptx', import.meta.url);
    const slide = openPresentation(readFileSync(file)).slideAt(1)?.parts.slide;
    let nodes = slide?.timing?.tnLst;
    for (const type of ['par', 'seq', 'par', 'par', 'par']) {
        const current = nodes?.[0];
        if (!current || !('cTn' in current)) expect.fail('缺少容器节点');
        expect(current.type).toBe(type);
        nodes = current.cTn.childTnLst;
    }
    expect(nodes).toMatchObject([
        { type: 'set', to: { type: 'strVal', val: 'visible' } },
        ...['ppt_x', 'ppt_y'].map((name) => ({
            type: 'anim',
            calcmode: 'lin',
            valueType: 'num',
            cBhvr: { attrNameLst: [name], cTn: { dur: 500 } },
            tavLst: [
                { tm: 0, val: { type: 'strVal', val: name === 'ppt_x' ? '#ppt_x' : '1+#ppt_h/2' } },
                { tm: 100000, val: { type: 'strVal', val: `#${name}` } },
            ],
        })),
    ]);
});

it('同一演示文稿保留原生颜色、运动路径、缩放和旋转声明', () => {
    const file = new URL(
        '../fixtures/powerpoint-native/timing/shape-transforms.pptx',
        import.meta.url,
    );
    const pres = openPresentation(readFileSync(file));
    function effects(nodes: readonly SlideTimeNode[]): SlideTimeNode[] {
        return nodes.flatMap((node) =>
            'cTn' in node ? effects(node.cTn.childTnLst ?? []) : [node],
        );
    }
    const [first, second] = pres
        .slides()
        .map((slide) => effects(slide.parts.slide.timing?.tnLst ?? []));
    expect(first).toEqual(
        expect.arrayContaining([
            expect.objectContaining({ type: 'animEffect', transition: 'in', filter: 'fade' }),
            expect.objectContaining({
                type: 'animClr',
                clrSpc: 'rgb',
                dir: 'cw',
                to: { type: 'schemeClr', val: 'accent2', transforms: [] },
            }),
            expect.objectContaining({
                type: 'animMotion',
                origin: 'layout',
                path: 'M 0 0 L 0 0.25 E',
                pathEditMode: 'relative',
                ptsTypes: '',
            }),
            expect.objectContaining({ type: 'animScale', by: { x: 150000, y: 150000 } }),
        ]),
    );
    expect(second).toMatchObject([{ type: 'animRot', by: 21600000 }]);
});
