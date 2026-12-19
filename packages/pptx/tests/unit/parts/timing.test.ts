import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { describe, expect, it } from 'vitest';
import { parseSlideLayoutPart } from '../../../src/parts/slide-layout/index.js';
import { parseSlideMasterPart } from '../../../src/parts/slide-master/index.js';
import { parseSlidePart } from '../../../src/parts/slide/index.js';
import { canvas, ext, part, requiredMaster, xml } from '../layout-master.js';

const ids = 'spid="2" grpId="0"';
const paragraph = `<p:bldP ${ids}/>`;
const template = '<p:tmpl lvl="0"><p:tnLst><p:par><p:cTn id="1"/></p:par></p:tnLst></p:tmpl>';
function parse(body: string, strict = false) {
    return parseSlidePart(part(xml('sld', canvas + body, '', strict))).timing;
}
function list(body: string) {
    return `<p:bldLst>${body}</p:bldLst>`;
}
function timing(body: string) {
    return `<p:timing>${body}</p:timing>`;
}
function graphic(body: string) {
    return `<p:bldGraphic ${ids}>${body}</p:bldGraphic>`;
}
const invalid = expect.objectContaining({ code: 'INVALID_SLIDE', path: '/test.xml' });

describe('动画构建列表', () => {
    it('区分省略时间线、空时间线、空模板列表和重复构建', () => {
        expect(parse('')).toBeUndefined();
        expect(parse('<p:timing/>')).toStrictEqual({
            bldLst: undefined,
            extLst: [],
            extLstMod: undefined,
        });
        const t = parse(
            timing(
                list(`${paragraph}<p:bldP ${ids} advAuto="indefinite"><p:tmplLst/></p:bldP>`) + ext,
            ),
        );
        expect(t).toMatchObject({
            extLstMod: true,
            extLst: [{ uri: 'test', type: 'unknown' }],
            bldLst: [
                {
                    type: 'bldP',
                    spid: 2,
                    grpId: 0,
                    uiExpand: undefined,
                    build: undefined,
                    rev: undefined,
                    bldLvl: undefined,
                    animBg: undefined,
                    autoUpdateAnimBg: undefined,
                    advAuto: undefined,
                    tmplLst: undefined,
                },
                { type: 'bldP', advAuto: 'indefinite', tmplLst: [] },
            ],
        });
    });
    it.each([true, false])('三种宿主保留混合顺序、模板和图形选择组 strict=%s', (strict) => {
        const body = timing(
            list(`<p:bldP ${ids} build=" p " uiExpand="false" bldLvl="4294967295" animBg="true" autoUpdateAnimBg="0" rev="1" advAuto="0"><p:tmplLst>${template.repeat(9)}</p:tmplLst></p:bldP>
    <p:bldDgm ${ids} bld="depthByNode"/><p:bldOleChart ${ids} bld="series" animBg="0"/>${graphic('<p:bldAsOne/>')}${graphic('<p:bldSub><a:bldChart bld="categoryEl" animBg="1"/></p:bldSub>')}${graphic('<p:bldSub><a:bldDgm bld="lvlOne" rev="false"/></p:bldSub>')}`),
        );
        const expected = [
            {
                type: 'bldP',
                build: 'p',
                uiExpand: false,
                bldLvl: 4294967295,
                animBg: true,
                autoUpdateAnimBg: false,
                rev: true,
                advAuto: 0,
                tmplLst: Array(9).fill({ lvl: 0 }),
            },
            { type: 'bldDgm', bld: 'depthByNode' },
            { type: 'bldOleChart', bld: 'series', animBg: false },
            { type: 'bldGraphic', build: { type: 'bldAsOne' } },
            {
                type: 'bldGraphic',
                build: {
                    type: 'bldSub',
                    value: { type: 'bldChart', bld: 'categoryEl', animBg: true },
                },
            },
            {
                type: 'bldGraphic',
                build: { type: 'bldSub', value: { type: 'bldDgm', bld: 'lvlOne', rev: false } },
            },
        ];
        expect(parse(body, strict)?.bldLst).toMatchObject(expected);
        expect(
            parseSlideLayoutPart(part(xml('sldLayout', canvas + body, '', strict))).timing?.bldLst,
        ).toMatchObject(expected);
        expect(
            parseSlideMasterPart(part(xml('sldMaster', requiredMaster + body, '', strict))).timing
                ?.bldLst,
        ).toMatchObject(expected);
    });
    it.each([
        '<p:bad/>',
        list(''),
        `${list(paragraph)}<p:tnLst/>`,
        ext + list(paragraph),
        list(paragraph).repeat(2),
        '<p:tnLst/><p:tnLst/>',
    ])('拒绝非法时间线结构 %s', (body) => {
        expect(() => parse(timing(body))).toThrow(invalid);
    });
    it.each([
        '<p:bldP spid="2"/>',
        '<p:bldDgm grpId="0"/>',
        '<p:bldP spid="-1" grpId="0"/>',
        `<p:unknown ${ids}/>`,
        `<p:bldP ${ids} advAuto="-1"/>`,
        `<p:bldP ${ids} build="byParagraph"/>`,
        `<p:bldP ${ids} bldLvl="4294967296"/>`,
        `<p:bldDgm ${ids} bld="one"/>`,
        `<p:bldOleChart ${ids} animBg="yes"/>`,
        `<p:bldP ${ids}><p:tmplLst><p:tmpl/></p:tmplLst></p:bldP>`,
        `<p:bldP ${ids}><p:tmplLst>${template.repeat(10)}</p:tmplLst></p:bldP>`,
        graphic(''),
        graphic('<p:bldAsOne/><p:bldSub/>'),
    ])('拒绝非法构建 %#', (body) => {
        expect(() => parse(timing(list(body)))).toThrow(invalid);
    });
    it.each([
        '',
        '<p:bldDgm/>',
        '<a:bldDgm/><a:bldChart/>',
        '<a:bldChart bld="whole"/>',
        '<a:bldDgm rev="2"/>',
        '<a:bldDgm><a:x/></a:bldDgm>',
    ])('包装图形构建错误 %s', (body) => {
        expect(() => parse(timing(list(graphic(`<p:bldSub>${body}</p:bldSub>`))))).toThrow(
            expect.objectContaining({
                code: 'INVALID_SLIDE',
                path: '/test.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
});
