import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS as main,
    readDrawingShapeProperties,
    DRAWINGML_MAIN_STRICT_NS as strict,
} from '../src/index.js';

function shape(body: string, ns: string = main) {
    return readXml(`<c:spPr xmlns:c="urn:chart" xmlns:a="${ns}">${body}</c:spPr>`, (r) =>
        readDrawingShapeProperties(r, r.readRoot(), ns, 'INVALID_CHART', '/chart.xml'),
    );
}
function custom(body: string) {
    return `<a:custGeom>${body}</a:custGeom>`;
}
function path(commands: string) {
    return custom(`<a:pathLst><a:path>${commands}</a:path></a:pathLst>`);
}
const pt = '<a:pt x="0" y="1"/>';

describe('形状几何', () => {
    it('区分省略、空列表和空路径，保留后续填充', () => {
        expect(shape('').custGeom).toBeUndefined();
        expect(shape('<a:prstGeom prst="line"/>').prstGeom?.avLst).toBeUndefined();
        expect(shape(custom('<a:pathLst/>')).custGeom).toStrictEqual({
            avLst: undefined,
            gdLst: undefined,
            ahLst: undefined,
            cxnLst: undefined,
            rect: undefined,
            pathLst: [],
        });
        const result = shape(
            `${custom('<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:pathLst><a:path/></a:pathLst>')}<a:noFill/>`,
        );
        expect(result.fill?.type).toBe('noFill');
        expect(result.custGeom).toStrictEqual({
            avLst: [],
            gdLst: [],
            ahLst: [],
            cxnLst: [],
            rect: undefined,
            pathLst: [
                {
                    w: undefined,
                    h: undefined,
                    fill: undefined,
                    stroke: undefined,
                    extrusionOk: undefined,
                    commands: [],
                },
            ],
        });
    });
    it.each([main, strict])('保留导向公式、物理单位和引用，按命名空间过滤 %s', (ns) => {
        const result = shape(
            custom(`
            <a:avLst><a:gd name=" adj   Y " fmla=" val  0 "/></a:avLst>
            <a:ahLst><a:ahXY gdRefY=" adj Y " minY="-0" maxY="h"><a:pos x="1mm" y="-0.5pt"/></a:ahXY>
            <a:ahPolar minR="0" minAng="-5400000" maxAng="3cd4"><a:pos x="hc" y="vc"/></a:ahPolar></a:ahLst>
            <c:pathLst/><a:pathLst><a:path w="0" h="27273042316900" fill=" norm " stroke="true" extrusionOk="0">
            <c:lnTo/><a:moveTo><c:pt/><a:pt x="+2" y="-1"/></a:moveTo>
            <a:arcTo wR="r" hR="3" stAng="3cd4" swAng="-1"/></a:path></a:pathLst>`),
            ns,
        );
        expect(result.custGeom).toMatchObject({
            avLst: [{ name: 'adj Y', fmla: ' val  0 ' }],
            ahLst: [
                {
                    type: 'ahXY',
                    gdRefY: 'adj Y',
                    minY: 0,
                    maxY: 'h',
                    pos: { x: '1mm', y: '-0.5pt' },
                },
                {
                    type: 'ahPolar',
                    minR: 0,
                    minAng: -5400000,
                    maxAng: '3cd4',
                    pos: { x: 'hc', y: 'vc' },
                },
            ],
            pathLst: [
                {
                    w: 0,
                    h: 27273042316900,
                    fill: 'norm',
                    stroke: true,
                    extrusionOk: false,
                    commands: [
                        { type: 'moveTo', pt: { x: 2, y: -1 } },
                        { type: 'arcTo', wR: 'r', hR: 3, stAng: '3cd4', swAng: -1 },
                    ],
                },
            ],
        });
    });
    it('联合类型中超出整数范围的 token 保持原文，避免精度丢失', () => {
        const command =
            '<a:arcTo wR="9007199254740993" hR="-27273042329600" stAng="2147483648" swAng="-2147483648"/>';
        expect(shape(path(command)).custGeom?.pathLst[0]?.commands[0]).toEqual({
            type: 'arcTo',
            wR: '9007199254740993',
            hR: -27273042329600,
            stAng: '2147483648',
            swAng: -2147483648,
        });
    });
    it.each(['none', 'norm', 'lighten', 'lightenLess', 'darken', 'darkenLess'])(
        '路径填充 %s',
        (fill) => {
            expect(
                shape(
                    custom(
                        `<a:pathLst><a:path fill="${fill}" stroke="0" extrusionOk="1"/></a:pathLst>`,
                    ),
                ).custGeom?.pathLst[0],
            ).toMatchObject({ fill, stroke: false, extrusionOk: true });
        },
    );
    it.each([
        '<a:prstGeom prst="line"><a:avLst/><a:avLst/></a:prstGeom>',
        '<a:prstGeom prst="rect"><a:avLst><a:gd name="adj"/></a:avLst></a:prstGeom>',
        `${custom('<a:pathLst/>')}<a:prstGeom prst="line"/>`,
        custom(''),
        custom('<c:pathLst/>'),
        custom('<a:pathLst/><a:pathLst/>'),
        custom('<a:gdLst/><a:avLst/><a:pathLst/>'),
        custom('<a:gdLst><a:gd fmla="val 0"/></a:gdLst><a:pathLst/>'),
        custom('<a:ahLst><a:ahXY/></a:ahLst><a:pathLst/>'),
        custom(
            '<a:ahLst><a:ahPolar><a:pos x="0" y="1"/><a:pos x="0" y="1"/></a:ahPolar></a:ahLst><a:pathLst/>',
        ),
        custom('<a:cxnLst><a:cxn><a:pos x="0" y="1"/></a:cxn></a:cxnLst><a:pathLst/>'),
        custom('<a:rect l="0" r="w" t="0"/><a:pathLst/>'),
        ...[
            'w="-1"',
            'h="27273042316901"',
            'w="1mm"',
            'fill="auto"',
            'stroke="yes"',
            'extrusionOk="2"',
        ].map((attrs) => custom(`<a:pathLst><a:path ${attrs}/></a:pathLst>`)),
        path('<a:moveTo/>'),
        path('<a:lnTo><a:pt x="0"/></a:lnTo>'),
        path(`<a:lnTo>${pt.repeat(2)}</a:lnTo>`),
        path(`<a:quadBezTo>${pt}</a:quadBezTo>`),
        path(`<a:cubicBezTo>${pt.repeat(4)}</a:cubicBezTo>`),
        path('<a:arcTo wR="3" hR="3" stAng="0"/>'),
        path(`<a:close>${pt}</a:close>`),
        path(pt),
    ])('拒绝非法几何，保留宿主错误码与 Part 路径 %s', (body) => {
        expect(() => shape(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});
