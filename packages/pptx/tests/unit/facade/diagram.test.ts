import { DRAWINGML_DIAGRAM_NS, DRAWINGML_DIAGRAM_STRICT_NS } from '@ooxml-inspector/drawingml';
import { expect, it } from 'vitest';
import { deck, graphicFrame, slide } from './slide-deck.js';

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
