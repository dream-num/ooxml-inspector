import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { expect, it } from 'vitest';
import { parseSlidePart } from '../../../src/parts/slide/index.js';
import { canvas, part, xml } from '../layout-master.js';

function parse(kind: string, attrs = '', payload = '', strict = false) {
    const common = '<p:cBhvr by="common"><p:cTn/><p:tgtEl><p:sldTgt/></p:tgtEl></p:cBhvr>';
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
it.each([true, false])('运动路径保留原文，坐标不按固定百分比裁剪 Strict=%s', (strict) => {
    const xy = `x="${strict ? '-150%' : '-150000'}" y="0%"`;
    expect(
        parse(
            'animMotion',
            'origin="parent" path=" M 0 0 E " ptsTypes="" pathEditMode="fixed" rAng="-60000"',
            `<p:by ${xy}/><p:from ${xy}/><p:to ${xy}/><p:rCtr ${xy}/>`,
            strict,
        ),
    ).toMatchObject({
        type: 'animMotion',
        origin: 'parent',
        path: ' M 0 0 E ',
        ptsTypes: '',
        pathEditMode: 'fixed',
        rAng: -60000,
        by: { x: -150000, y: 0 },
        from: { x: -150000 },
        to: { y: 0 },
        rCtr: { x: -150000, y: 0 },
        cBhvr: { by: 'common' },
    });
    expect(parse('animScale', 'zoomContents="0"', `<p:by ${xy}/>`, strict)).toMatchObject({
        by: { x: -150000, y: 0 },
        from: undefined,
        to: undefined,
        zoomContents: false,
    });
});
it('旋转属性允许有符号角度且区分显式零', () => {
    expect(parse('animRot', 'by="-2147483648" from="0" to="2147483647"')).toMatchObject({
        by: -2147483648,
        from: 0,
        to: 2147483647,
    });
    expect(parse('animRot')).toMatchObject({ by: undefined, from: undefined, to: undefined });
});
it.each([true, false])('保留颜色空间、方向、相对变化与主题色 Strict=%s', (strict) => {
    const by = `<p:by><p:rgb r="${strict ? '-100%' : '-100000'}" g="0%" b="100%"/></p:by>`;
    const from = '<p:from><a:srgbClr val="AABBCC"/></p:from>';
    const to = '<p:to><a:schemeClr val="accent2"><a:tint val="50%"/></a:schemeClr></p:to>';
    expect(parse('animClr', 'clrSpc="rgb" dir="ccw"', by + from + to, strict)).toMatchObject({
        clrSpc: 'rgb',
        dir: 'ccw',
        by: { type: 'rgb', r: -100000, g: 0, b: 100000 },
        from: { type: 'srgbClr', val: 'AABBCC' },
        to: { type: 'schemeClr', val: 'accent2', transforms: [{ type: 'tint', val: 50000 }] },
    });
    expect(
        parse('animClr', '', '<p:by><p:hsl h="-1" s="100%" l="-50%"/></p:by>', strict),
    ).toMatchObject({
        clrSpc: undefined,
        dir: undefined,
        by: { type: 'hsl', h: -1, s: 100000, l: -50000 },
    });
});
it.each([
    ['evt', 'onstopaudio'],
    ['call', ' play '],
    ['verb', 'abc'],
    ['verb', ''],
])('仅记录 %s 命令原始声明', (kind, cmd) => {
    expect(parse('cmd', `type="${kind}" cmd="${cmd}"`)).toMatchObject({
        type: 'cmd',
        commandType: kind,
        cmd,
    });
});
it.each([
    ['cmd', 'type="bad"', ''],
    ['animScale', 'zoomContents="yes"', ''],
    ['animScale', '', '<p:rCtr x="0" y="1"/>'],
    ['animScale', '', '<p:by x="0"/>'],
    ['animMotion', 'origin="fixed"', ''],
    ['animMotion', '', '<p:to x="0" y="0"/><p:from x="0" y="0"/>'],
    ['animRot', 'to="2147483648"', ''],
    ['animRot', '', '<p:by/>'],
    ['animClr', 'dir="bad"', ''],
    ['animClr', '', '<p:by/>'],
    ['animClr', '', '<p:by><p:rgb r="0" g="0"/></p:by>'],
    ['animClr', '', '<p:by><p:hsl h="0" s="0" l="0"/><p:rgb r="0" g="0" b="0"/></p:by>'],
])('拒绝非法声明 %#', (kind, attrs, body) => {
    expect(() => parse(kind, attrs, body)).toThrow(
        expect.objectContaining({ code: 'INVALID_SLIDE', path: '/test.xml' }),
    );
});
it.each([
    ['animScale', '<p:by x="1" y="0%"/>'],
    ['animClr', '<p:by><p:rgb r="101%" g="0%" b="0%"/></p:by>'],
    ['animClr', '<p:from/>'],
])('包装百分比或颜色错误 %#', (kind, body) => {
    expect(() => parse(kind, '', body, true)).toThrow(
        expect.objectContaining({ code: 'INVALID_SLIDE', cause: expect.any(DrawingMlError) }),
    );
});
