import { DRAWINGML_DIAGRAM_NS, DRAWINGML_DIAGRAM_STRICT_NS } from '@ooxml-inspector/drawingml';
import { strToU8 } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { deck, graphicFrame, group, rel, slide } from './slide-deck.js';

const attrs = 'r:dm="d" r:lo="l" r:qs="q" r:cs="c"';
function ids(attributes = attrs, ns = DRAWINGML_DIAGRAM_NS) {
    return `<x:relIds xmlns:x="${ns}" ${attributes}/>`;
}
function model(payload: string, strict = false) {
    return deck({ first: slide(graphicFrame(payload), strict) });
}
function declarations(pres: ReturnType<typeof deck>) {
    const frame = pres.slideAt(0)?.parts.slide.cSld.spTree.children[0];
    if (frame?.type !== 'graphicFrame') throw new Error('缺少图形框');
    return frame.graphic.diagramRelIds;
}

it.each([false, true])('按命名空间和声明顺序保留直接关系，不解引用（Strict=%s）', (strict) => {
    const ns = strict ? DRAWINGML_DIAGRAM_STRICT_NS : DRAWINGML_DIAGRAM_NS;
    const other = strict ? DRAWINGML_DIAGRAM_NS : DRAWINGML_DIAGRAM_STRICT_NS;
    const item = ids(attrs, ns);
    const pres = model(
        `${item + ids('', other)}<wrapper>${item}</wrapper>${ids(attrs.replace('"d"', '""'), ns)}${item}`,
        strict,
    );
    const full = { dm: 'd', lo: 'l', qs: 'q', cs: 'c' };
    expect(declarations(pres)).toEqual([full, { ...full, dm: '' }, full]);
    expect(pres.diagnostics()).toEqual([]);
});
it.each(['lo', 'qs', 'cs'])('单缺 %s 时保留省略，诊断仅聚合一次', (attribute) => {
    const pres = model(ids(attrs.replace(`r:${attribute}=`, `${attribute}=`)));
    expect(pres.diagnostics()).toEqual([]);
    expect(declarations(pres)).toStrictEqual([
        { dm: 'd', lo: 'l', qs: 'q', cs: 'c', [attribute]: undefined },
    ]);
    const part = pres.slideAt(0)?.parts.slide;
    expect(part?.diagnostics).toMatchObject([
        {
            code: 'MISSING_REQUIRED_ATTRIBUTE',
            path: '/pages/one.xml',
            element: 'relIds',
            attribute,
        },
    ]);
    expect(part?.diagnostics[0]).not.toHaveProperty('rawValue');
    expect(pres.diagnostics()).toEqual(part?.diagnostics);
});
it.each([
    ids(attrs.replace('r:dm', 'dm')),
    ids('r:dm="d" r:lo="l"'),
    ids('r:dm="d"'),
    ids().replace('/>', '><x:pt/></x:relIds>'),
])('拒绝缺少数据关系、多项缺失或非法子元素 %s', (payload) => {
    expect(() => declarations(model(payload))).toThrowError(
        expect.objectContaining({ code: 'INVALID_SLIDE', path: '/pages/one.xml' }),
    );
});

it('按全部分支与组合内的声明顺序加载图示，按路径缓存并聚合诊断', () => {
    const frame = graphicFrame(ids());
    const pres = deck({
        objects: `<mc:AlternateContent><mc:Choice Requires="cx"><p:grpSp>${group}${frame}</p:grpSp></mc:Choice><mc:Fallback>${graphicFrame(ids(attrs.replace('"d"', '"alias"')))}</mc:Fallback></mc:AlternateContent>`,
        chartRel:
            rel('d', 'diagramData', '../b.xml') +
            rel('alias', 'diagramData', '../B.xml', false, OFFICE_REL_STRICT_NS),
        chartB: strToU8(
            `<dataModel xmlns="${DRAWINGML_DIAGRAM_NS}"><ptLst><pt modelId="0"><prSet><extLst/></prSet></pt></ptLst></dataModel>`,
        ),
    });
    const parts = pres.slideAt(0)?.parts;
    expect(pres.diagnostics()).toEqual([]);
    const data = parts?.diagramData();
    expect(data?.map((part) => part.path)).toEqual(['/b.xml', '/b.xml']);
    expect(data?.[0]).toBe(data?.[1]);
    expect(parts?.diagramData()).toBe(data);
    expect(pres.diagnostics()).toMatchObject([
        { path: '/b.xml', element: 'extLst', code: 'UNEXPECTED_ELEMENT' },
    ]);
    expect(pres.slideAt(1)?.parts.diagramData()).toEqual([]);
});

it.each([
    ['', '/pages/one.xml'],
    [rel('d', 'chart', '../b.xml'), '/pages/one.xml'],
    [rel('d', 'diagramData', 'https://example.org/a', true), '/pages/one.xml'],
    [rel('d', 'diagramData', '../missing.xml'), '/missing.xml'],
    [rel('d', 'diagramData', '../b.xml'), '/b.xml'],
])('按需拒绝不合法的数据目标 %s', (chartRel, path) => {
    const pres = deck({ objects: graphicFrame(ids()), chartRel });
    expect(declarations(pres)).toHaveLength(1);
    expect(() => pres.slideAt(0)?.parts.diagramData()).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING', path }),
    );
});

it.each([
    ['diagramLayouts', 'diagramLayout', 'lo', 'l', 'layoutDef'],
    ['diagramColors', 'diagramColors', 'cs', 'c', 'colorsDef'],
    ['diagramQuickStyles', 'diagramQuickStyle', 'qs', 'q', 'styleDef'],
] as const)('%s 按自身声明按需加载，跳过省略并保留重复引用', (method, kind, attr, id, root) => {
    const missing = ids(attrs.replace(`r:${attr}=`, `${attr}=`));
    const pres = deck({
        objects: graphicFrame(ids() + missing + ids()),
        chartRel: rel(id, kind, '../b.xml'),
        chartB: strToU8(
            `<${root} xmlns="${DRAWINGML_DIAGRAM_NS}">${root === 'layoutDef' ? '<layoutNode/>' : '<styleLbl name="node"/>'}</${root}>`,
        ),
    });
    const parts = pres.slideAt(0)?.parts;
    if (!parts) throw new Error('缺少图示页');
    const loaded = parts[method]();
    expect(loaded.map((p) => p.path)).toEqual(['/b.xml', '/b.xml']);
    expect(loaded[0]).toBe(loaded[1]);
    expect(parts[method]()).toBe(loaded);
    expect(() => parts.diagramData()).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING' }),
    );
    expect(model(missing).slideAt(0)?.parts[method]()).toEqual([]);
    for (const chartRel of [
        rel(id, 'diagramData', '../b.xml'),
        rel(id, kind, '../missing.xml'),
        rel(id, kind, 'https://example.org', true),
    ]) {
        const bad = deck({ objects: graphicFrame(ids()), chartRel });
        expect(() => bad.slideAt(0)?.parts[method]()).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING' }),
        );
    }
});
