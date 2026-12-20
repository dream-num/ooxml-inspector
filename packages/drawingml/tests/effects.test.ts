import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    readDrawingGroupShapeProperties,
    readDrawingShapeProperties,
} from '../src/index.js';

function properties(content: string, strict = false, group = false) {
    const ns = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
    const host = group ? 'grpSpPr' : 'spPr';
    return readXml(`<a:${host} xmlns:a="${ns}" xmlns:x="urn:other">${content}</a:${host}>`, (r) => {
        const read = group ? readDrawingGroupShapeProperties : readDrawingShapeProperties;
        return read(r, r.readRoot(), ns, 'INVALID_DRAWING', '/drawing.xml');
    });
}

const color = '<a:schemeClr val="phClr"><a:alpha val="50%"/></a:schemeClr>';
function outer(attrs: string) {
    return `<a:effectLst><a:outerShdw ${attrs}>${color}</a:outerShdw></a:effectLst>`;
}

describe('绘图效果列表与外阴影', () => {
    it('区分省略、空列表、没有外阴影与显式零值', () => {
        expect(properties('').effectLst).toBeUndefined();
        expect(properties('<a:effectDag/>').effectLst).toBeUndefined();
        expect(properties('<a:effectLst/>').effectLst).toStrictEqual({
            glow: undefined,
            blur: undefined,
            fillOverlay: undefined,
            innerShdw: undefined,
            prstShdw: undefined,
            reflection: undefined,
            outerShdw: undefined,
            softEdge: undefined,
        });
        expect(
            properties('<a:effectLst><a:softEdge rad="0"/></a:effectLst>').effectLst?.outerShdw,
        ).toBeUndefined();
        expect(
            properties(outer('blurRad="0" dir="0" rotWithShape="false"')).effectLst?.outerShdw,
        ).toStrictEqual({
            blurRad: 0,
            dist: undefined,
            dir: 0,
            sx: undefined,
            sy: undefined,
            kx: undefined,
            ky: undefined,
            algn: undefined,
            rotWithShape: false,
            color: { type: 'schemeClr', val: 'phClr', transforms: [{ type: 'alpha', val: 50000 }] },
        });
    });
    it('组合形状的 Strict 外阴影接受负缩放，角度不换算', () => {
        const xml = outer(
            'blurRad="27273042316900" dist="0" dir="21599999" sx="-75.5%" sy="125%" kx="-5399999" ky="5399999" algn="tr" rotWithShape="1"',
        );
        expect(properties(xml, true, true).effectLst?.outerShdw).toMatchObject({
            blurRad: 27273042316900,
            dist: 0,
            dir: 21599999,
            sx: -75500,
            sy: 125000,
            kx: -5399999,
            ky: 5399999,
            algn: 'tr',
            rotWithShape: true,
        });
    });
    it('外阴影与其余效果按序共存，忽略其他命名空间的同名元素', () => {
        const xml = `<a:effectLst><a:blur/><a:glow><a:srgbClr val="112233"/></a:glow><x:outerShdw/>
        <a:outerShdw algn="ctr" sx="100000" sy="-20000">${color}</a:outerShdw>
        <a:reflection/><a:softEdge rad="10"/></a:effectLst>`;
        expect(properties(xml).effectLst?.outerShdw).toMatchObject({
            algn: 'ctr',
            sx: 100000,
            sy: -20000,
        });
    });
    it.each([
        'blurRad="-1"',
        'dist="27273042316901"',
        'dist="4pt"',
        'dir="-1"',
        'dir="21600000"',
        'kx="-5400000"',
        'ky="5400000"',
        'kx="1.25"',
        'algn="center"',
        'rotWithShape="yes"',
        'sx="1.5"',
        'sy="abc"',
    ])('拒绝非法外阴影属性 %s', (attrs) => {
        expect(() => properties(outer(attrs))).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
    it('Strict 拒绝不带百分号的缩放', () => {
        expect(() => properties(outer('sx="100000"'), true)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING' }),
        );
    });
    it.each([
        '<a:outerShdw/>',
        '<a:outerShdw><x:schemeClr val="phClr"/></a:outerShdw>',
        `<a:outerShdw>${color}${color}</a:outerShdw>`,
        `<a:outerShdw>${color}</a:outerShdw><a:outerShdw>${color}</a:outerShdw>`,
        `<a:reflection/><a:outerShdw>${color}</a:outerShdw>`,
        '<a:blur/><a:blur/>',
        '<a:softEdge rad="1"/><a:blur/>',
        '<a:other/>',
    ])('拒绝非法效果列表 %s', (content) => {
        expect(() => properties(`<a:effectLst>${content}</a:effectLst>`, false, true)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING' }),
        );
    });
    it.each([
        '<a:effectLst/><a:effectDag/>',
        '<a:effectLst/><a:effectLst/>',
        '<a:effectLst/><a:ln/>',
    ])('校验形状的外层顺序与互斥关系 %s', (xml) => {
        expect(() => properties(xml)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING' }),
        );
    });
});

describe('绘图发光与柔化边缘', () => {
    it('发光半径可省略，保留明确声明的零半径与颜色变换', () => {
        const xml = `<a:effectLst><a:glow>${color}</a:glow><a:softEdge rad="0"/></a:effectLst>`;
        const effects = properties(xml).effectLst;
        expect(effects?.glow).toStrictEqual({
            rad: undefined,
            color: { type: 'schemeClr', val: 'phClr', transforms: [{ type: 'alpha', val: 50000 }] },
        });
        expect(effects?.softEdge).toStrictEqual({ rad: 0 });
        const zero = xml.replace('<a:glow>', '<a:glow rad="0">');
        expect(properties(zero).effectLst?.glow?.rad).toBe(0);
    });
    it('Strict 组合形状按顺序保留发光、外阴影和柔化边缘，忽略其他命名空间', () => {
        const xml = `<a:effectLst><x:glow/><a:glow rad=" +27273042316900 ">${color}</a:glow>
            <a:outerShdw dist="22">${color}</a:outerShdw><x:softEdge/>
            <a:softEdge rad="27273042316900"/></a:effectLst>`;
        expect(properties(xml, true, true).effectLst).toMatchObject({
            glow: { rad: 27273042316900, color: { val: 'phClr' } },
            outerShdw: { dist: 22 },
            softEdge: { rad: 27273042316900 },
        });
    });
    it.each([
        '<a:glow/>',
        '<a:glow><x:srgbClr val="112233"/></a:glow>',
        '<a:glow><a:srgbClr val="GGGGGG"/></a:glow>',
        `<a:glow>${color}${color}</a:glow>`,
        `<a:glow>${color}</a:glow><a:glow>${color}</a:glow>`,
        '<a:softEdge/>',
        '<a:softEdge rad="1"><a:blur/></a:softEdge>',
        '<a:softEdge rad="1"/><a:softEdge rad="1"/>',
        `<a:softEdge rad="1"/><a:glow>${color}</a:glow>`,
        ...['-1', '27273042316901', '1.5', '1pt', '', '&#160;1'].flatMap((rad) => [
            `<a:glow rad="${rad}">${color}</a:glow>`,
            `<a:softEdge rad="${rad}"/>`,
        ]),
    ])('拒绝非法的发光或柔化边缘声明 %#', (body) => {
        expect(() => properties(`<a:effectLst>${body}</a:effectLst>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});

describe('内阴影', () => {
    it.each([false, true])('保留零值、角度上界、颜色变换及独立外阴影 strict=%s', (strict) => {
        const effects = properties(
            `<a:effectLst><a:innerShdw blurRad="0" dist="0" dir="21599999">${color}</a:innerShdw>
 <a:outerShdw dist="22">${color}</a:outerShdw></a:effectLst>`,
            strict,
        ).effectLst;
        expect(effects?.innerShdw).toStrictEqual({
            blurRad: 0,
            dist: 0,
            dir: 21599999,
            color: { type: 'schemeClr', val: 'phClr', transforms: [{ type: 'alpha', val: 50000 }] },
        });
        expect(effects?.outerShdw?.dist).toBe(22);
    });
    it.each([
        '<a:innerShdw/>',
        `<a:innerShdw>${color}${color}</a:innerShdw>`,
        ...['blurRad="-1"', 'dist="27273042316901"', 'dir="21600000"'].map(
            (attr) => `<a:innerShdw ${attr}>${color}</a:innerShdw>`,
        ),
    ])('拒绝不合法的内阴影 %s', (xml) => {
        expect(() => properties(`<a:effectLst>${xml}</a:effectLst>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});

describe('倒影', () => {
    it('区分省略和显式默认值，保留渐变及几何参数', () => {
        const effects = properties(
            '<a:effectLst><a:reflection blurRad="0" dist="38100" dir="5400000" fadeDir="21599999" stA="100000" stPos="0" endA="0.3%" endPos="55%" sx="120000" sy="-90000" kx="-5399999" ky="5399999" algn="bl" rotWithShape="0"><x:foreign/></a:reflection></a:effectLst>',
        ).effectLst;
        expect(effects?.reflection).toStrictEqual({
            blurRad: 0,
            dist: 38100,
            dir: 5400000,
            fadeDir: 21599999,
            stA: 100000,
            stPos: 0,
            endA: 300,
            endPos: 55000,
            sx: 120000,
            sy: -90000,
            kx: -5399999,
            ky: 5399999,
            algn: 'bl',
            rotWithShape: false,
        });
        const empty = properties('<a:effectLst><a:reflection/></a:effectLst>').effectLst
            ?.reflection;
        expect(empty).toBeDefined();
        expect(Object.values(empty ?? {}).every((v) => v === undefined)).toBe(true);
    });
    it('Strict 组合形状使用百分数字面量', () => {
        const value = properties(
            '<a:effectLst><a:reflection stA="48%" endA="0%" sx="100%" sy="-90%"/></a:effectLst>',
            true,
            true,
        );
        expect(value.effectLst?.reflection).toMatchObject({
            stA: 48000,
            endA: 0,
            sx: 100000,
            sy: -90000,
        });
        expect(() =>
            properties('<a:effectLst><a:reflection stA="48000"/></a:effectLst>', true),
        ).toThrow();
    });
    it.each([
        '<a:reflection><a:blur/></a:reflection>',
        '<a:reflection/><a:reflection/>',
        ...[
            'stA="-1"',
            'endA="100001"',
            'endPos="101%"',
            'stPos="-1%"',
            'fadeDir="21600000"',
            'dir="-1"',
            'ky="5400000"',
            'algn="xx"',
            'blurRad="-1"',
            'rotWithShape="no"',
        ].map((attr) => `<a:reflection ${attr}/>`),
    ])('拒绝非法倒影 %s', (body) => {
        expect(() => properties(`<a:effectLst>${body}</a:effectLst>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});

describe('预设阴影', () => {
    it('保留预设名称、颜色和显式偏移，不补默认值', () => {
        const xml = `<a:effectLst><a:outerShdw>${color}</a:outerShdw><a:prstShdw prst=" shdw13 " dist="53882" dir="13500000"><a:schemeClr val="bg2"/></a:prstShdw><a:reflection/></a:effectLst>`;
        const list = properties(xml).effectLst;
        expect(list?.prstShdw).toMatchObject({
            prst: 'shdw13',
            dist: 53882,
            dir: 13500000,
            color: { val: 'bg2' },
        });
        expect(list?.outerShdw).toBeDefined();
        expect(list?.reflection).toBeDefined();
        const preset = (attrs: string) =>
            properties(
                `<a:effectLst><a:prstShdw ${attrs}>${color}</a:prstShdw></a:effectLst>`,
                true,
                true,
            ).effectLst?.prstShdw;
        expect(preset('prst="shdw1"')).toMatchObject({
            prst: 'shdw1',
            dir: undefined,
            dist: undefined,
        });
        expect(preset('prst="shdw20" dist="0" dir="0"')).toMatchObject({
            prst: 'shdw20',
            dist: 0,
            dir: 0,
        });
    });
    it.each([
        '<a:prstShdw prst="shdw1"/>',
        `<a:prstShdw prst="shdw2">${color}${color}</a:prstShdw>`,
        ...[
            '',
            'prst="shdw0"',
            'prst="shdw21"',
            'prst="shdw01"',
            'prst="shdw2" dir="21600000"',
            'prst="shdw3" dist="-1"',
        ].map((attr) => `<a:prstShdw ${attr}>${color}</a:prstShdw>`),
    ])('拒绝非法预设阴影 %s', (body) => {
        expect(() => properties(`<a:effectLst>${body}</a:effectLst>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});

describe('模糊与填充叠加', () => {
    it('同时保留显式零、关闭扩张和独立填充', () => {
        const list = properties(
            `<a:effectLst><a:blur rad="0" grow="0"/><a:fillOverlay blend=" mult "><a:solidFill>${color}</a:solidFill></a:fillOverlay></a:effectLst>`,
            true,
            true,
        ).effectLst;
        expect(list?.blur).toStrictEqual({ rad: 0, grow: false });
        expect(list?.fillOverlay).toMatchObject({
            blend: 'mult',
            fill: { type: 'solidFill', color: { val: 'phClr' } },
        });
        expect(properties('<a:effectLst><a:blur/></a:effectLst>').effectLst?.blur).toStrictEqual({
            rad: undefined,
            grow: undefined,
        });
    });
    it.each(['over', 'mult', 'screen', 'darken', 'lighten'])('允许 %s 混合模式', (blend) => {
        const xml = `<a:effectLst><a:fillOverlay blend="${blend}"><a:noFill/></a:fillOverlay></a:effectLst>`;
        expect(properties(xml).effectLst?.fillOverlay).toStrictEqual({
            blend,
            fill: { type: 'noFill' },
        });
    });
    it.each([
        '<a:blur rad="-1"/>',
        '<a:blur grow="x"/>',
        '<a:blur><a:noFill/></a:blur>',
        '<a:fillOverlay/>',
        '<a:fillOverlay blend="over"/>',
        '<a:fillOverlay blend="bad"><a:noFill/></a:fillOverlay>',
        '<a:fillOverlay blend="screen"><a:noFill/><a:noFill/></a:fillOverlay>',
        '<a:fillOverlay blend="darken"><a:blur/></a:fillOverlay>',
    ])('拒绝非法效果 %s', (body) => {
        expect(() => properties(`<a:effectLst>${body}</a:effectLst>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});
