import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { expect, it } from 'vitest';
import { parseSlidePart } from '../../../src/parts/slide/index.js';
import { canvas, part, xml } from '../layout-master.js';

function parse(kind: string, attrs = '', payload = '', strict = false) {
    const common = '<p:cBhvr to="common"><p:cTn/><p:tgtEl><p:sldTgt/></p:tgtEl></p:cBhvr>';
    return parseSlidePart(
        part(
            xml(
                'sld',
                `${canvas}<p:timing><p:tnLst><p:${kind} ${attrs}>${common}${payload}</p:${kind}></p:tnLst></p:timing>`,
                '',
                strict,
            ),
        ),
    ).timing?.tnLst?.[0];
}
const invalid = expect.objectContaining({ code: 'INVALID_SLIDE', path: '/test.xml' });
it.each([true, false])('读取关键帧并保留空公式、时间与值省略态 Strict=%s', (strict) => {
    const node = parse(
        'anim',
        'calcmode="fmla" valueType="num" by="" from="0" to="100%"',
        `<p:tavLst>
 <p:tav/><p:tav tm="indefinite" fmla=""/><p:tav tm="${strict ? '25%' : '25000'}" fmla=" #x "><p:val><p:fltVal val="1.25E-1"/></p:val></p:tav>
 <p:tav tm="100%"><p:val><p:strVal val="1+#ppt_h/2"/></p:val></p:tav></p:tavLst>`,
        strict,
    );
    expect(node).toMatchObject({
        type: 'anim',
        cBhvr: { to: 'common' },
        calcmode: 'fmla',
        valueType: 'num',
        by: '',
        from: '0',
        to: '100%',
        tavLst: [
            { tm: undefined, fmla: undefined, val: undefined },
            { tm: 'indefinite', fmla: '', val: undefined },
            { tm: 25000, fmla: ' #x ', val: { type: 'fltVal', val: '1.25E-1' } },
            { tm: 100000, val: { type: 'strVal', val: '1+#ppt_h/2' } },
        ],
    });
    expect(
        parse(
            'animEffect',
            'transition="in" filter="blinds(horizontal)" prLst=""',
            '<p:progress><p:clrVal><a:schemeClr val="accent1"/></p:clrVal></p:progress>',
            strict,
        ),
    ).toMatchObject({
        type: 'animEffect',
        transition: 'in',
        filter: 'blinds(horizontal)',
        prLst: '',
        progress: { type: 'clrVal', color: { type: 'schemeClr', val: 'accent1' } },
    });
});
it('省略列表与空列表分开，设置值与通用属性互不覆盖', () => {
    expect(parse('anim')).toMatchObject({ tavLst: undefined });
    expect(parse('anim', '', '<p:tavLst/>')).toMatchObject({ tavLst: [] });
    expect(parse('set')).toMatchObject({ to: undefined, cBhvr: { to: 'common' } });
    expect(parse('animEffect')).toMatchObject({
        progress: undefined,
        transition: undefined,
        filter: undefined,
        prLst: undefined,
    });
});
it.each([
    ['boolVal', 'false', false],
    ['intVal', '-2147483648', -2147483648],
    ['strVal', '', ''],
    ['fltVal', 'NaN', 'NaN'],
    ['fltVal', '-INF', '-INF'],
    ['fltVal', 'INF', 'INF'],
    ['fltVal', '-.125', '-.125'],
    ['fltVal', '+2.e5', '+2.e5'],
] as const)('保留 %s %s', (type, raw, val) => {
    expect(parse('set', '', `<p:to><p:${type} val="${raw}"/></p:to>`)).toMatchObject({
        to: { type, val },
    });
});
it.each([
    '',
    '<p:bad/>',
    '<p:boolVal val="yes"/>',
    '<p:intVal val="2147483648"/>',
    '<p:fltVal val=""/>',
    '<p:fltVal val="0x1"/>',
    '<p:fltVal val="1e"/>',
    '<p:strVal/>',
    '<p:strVal val=""><p:bad/></p:strVal>',
    '<p:intVal val="1"/><p:intVal val="2"/>',
])('拒绝无效动画值 %s', (body) => {
    expect(() => parse('set', '', `<p:to>${body}</p:to>`)).toThrow(invalid);
});
it.each([
    ['anim', 'calcmode="linear"', ''],
    ['anim', 'valueType="float"', ''],
    ['animEffect', 'transition="fade"', ''],
    ['anim', '', '<p:tavLst><p:bad/></p:tavLst>'],
    ['anim', '', '<p:tavLst><p:tav><p:val/></p:tav></p:tavLst>'],
    ['anim', '', '<p:tavLst/><p:tavLst/>'],
])('拒绝非法行为声明 %#', (kind, attrs, body) => {
    expect(() => parse(kind, attrs, body)).toThrow(invalid);
});
it.each([
    '<p:tav tm="100000"/>',
    '<p:tav tm="101%"/>',
    '<p:tav><p:val><p:clrVal/></p:val></p:tav>',
])('保留关键帧底层错误 %s', (body) => {
    expect(() => parse('anim', '', `<p:tavLst>${body}</p:tavLst>`, true)).toThrow(
        expect.objectContaining({ code: 'INVALID_SLIDE', cause: expect.any(DrawingMlError) }),
    );
});
