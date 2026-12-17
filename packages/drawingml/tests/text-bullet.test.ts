import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
} from '../src/common/namespace.js';
import { drawingTextBodyToPlainText, readDrawingTextBody } from '../src/main/text-body.js';

function text(p: string, ns: string = DRAWINGML_MAIN_NS) {
    const rel = ns === DRAWINGML_MAIN_STRICT_NS ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    return readXml(
        `<x:txBody xmlns:x="urn:x" xmlns:a="${ns}" xmlns:r="${rel}"><a:bodyPr/><a:p>${p}</a:p></x:txBody>`,
        (r) => {
            r.readRoot();
            return readDrawingTextBody(r, ns, 'INVALID_CHART', '/chart.xml');
        },
    );
}

function props(s: string, ns: string = DRAWINGML_MAIN_NS) {
    return text(`<a:pPr>${s}</a:pPr>`, ns).paragraphs[0]?.pPr;
}
const invalid = expect.objectContaining({
    name: 'DrawingMlError',
    code: 'INVALID_CHART',
    path: '/chart.xml',
});

describe('绘图段落项目符号与编号', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])('段落和域各自保留四组声明 %s', (ns) => {
        const t = text(
            `<a:pPr><a:buClr><a:schemeClr val="accent3"><a:shade val="50%"/></a:schemeClr></a:buClr>
 <a:buSzPct val="0125%"/><a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/>
 <a:buChar char="◆"/><a:defRPr sz="1200"/></a:pPr>
 <a:r><a:t>Item</a:t></a:r>
 <a:fld id="{11111111-1111-1111-1111-111111111111}"><a:pPr>
 <a:buClrTx/><a:buSzTx/><a:buFontTx/><a:buAutoNum type=" romanUcPeriod " startAt="32767"/>
 </a:pPr><a:t>A</a:t></a:fld>`,
            ns,
        );
        const p = t.paragraphs[0];
        expect(p?.pPr).toMatchObject({
            bulletColor: {
                type: 'buClr',
                color: {
                    type: 'schemeClr',
                    val: 'accent3',
                    transforms: [{ type: 'shade', val: 50000 }],
                },
            },
            bulletSize: { type: 'buSzPct', val: 125000 },
            bulletFont: {
                type: 'buFont',
                font: { typeface: 'Wingdings', pitchFamily: 2, charset: 2 },
            },
            bullet: { type: 'buChar', char: '◆' },
            defRPr: { sz: 1200 },
        });
        expect(p?.runs[1]).toMatchObject({
            type: 'fld',
            pPr: {
                bulletColor: { type: 'buClrTx' },
                bulletSize: { type: 'buSzTx' },
                bulletFont: { type: 'buFontTx' },
                bullet: { type: 'buAutoNum', autoNumType: 'romanUcPeriod', startAt: 32767 },
            },
        });
        expect(drawingTextBodyToPlainText(t)).toBe('ItemA');
    });
    it('区分省略、取消项目符号和仅有格式的段落', () => {
        expect(props('<x:buClr/><x:buSzPts/><x:buFont/><x:buAutoNum/>')).toMatchObject({
            bulletColor: undefined,
            bulletSize: undefined,
            bulletFont: undefined,
            bullet: undefined,
        });
        expect(props('<a:buNone/>')?.bullet).toStrictEqual({ type: 'buNone' });
        expect(props('<a:buSzPts val="1400"/>')).toMatchObject({
            bulletSize: { type: 'buSzPts', val: 1400 },
            bullet: undefined,
        });
        for (const char of ['', ' ', 'ab', '➔']) {
            expect(props(`<a:buChar char="${char}"/>`)?.bullet).toStrictEqual({
                type: 'buChar',
                char,
            });
        }
    });
    it('省略起始值不补 1', () => {
        expect(props('<a:buAutoNum type="ea1ChsPlain"/>')?.bullet).toStrictEqual({
            type: 'buAutoNum',
            autoNumType: 'ea1ChsPlain',
            startAt: undefined,
        });
        expect(props('<a:buAutoNum type="hindiAlpha1Period" startAt="1"/>')?.bullet).toStrictEqual({
            type: 'buAutoNum',
            autoNumType: 'hindiAlpha1Period',
            startAt: 1,
        });
    });
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '图片保留关系、压缩状态和空引用 %s',
        (ns) => {
            expect(
                props(
                    '<a:buBlip><x:blip/><a:blip r:embed="rId2" r:link="rId3" cstate=" print "/></a:buBlip>',
                    ns,
                )?.bullet,
            ).toStrictEqual({
                type: 'buBlip',
                blip: { embed: 'rId2', link: 'rId3', cstate: 'print', effects: [], extLst: [] },
            });
            expect(
                props('<a:buBlip><a:blip link="rId4" x:embed="rId2"/></a:buBlip>', ns)?.bullet,
            ).toStrictEqual({
                type: 'buBlip',
                blip: {
                    embed: undefined,
                    link: undefined,
                    cstate: undefined,
                    effects: [],
                    extLst: [],
                },
            });
        },
    );
    it('只在 Transitional 接受原生百分比整数', () => {
        for (const val of [25000, 125500, 400000]) {
            const s = `<a:buSzPct val="${val}"/>`;
            expect(props(s)?.bulletSize).toStrictEqual({ type: 'buSzPct', val });
            expect(() => props(s, DRAWINGML_MAIN_STRICT_NS)).toThrowError(invalid);
        }
        for (const ns of [DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS]) {
            for (const val of [25, 400])
                expect(props(`<a:buSzPct val="${val}%"/>`, ns)?.bulletSize).toStrictEqual({
                    type: 'buSzPct',
                    val: val * 1000,
                });
            for (const val of [100, 400000])
                expect(props(`<a:buSzPts val="${val}"/>`, ns)?.bulletSize).toStrictEqual({
                    type: 'buSzPts',
                    val,
                });
        }
    });
    it.each([
        '<a:buClr/>',
        '<a:buClr><a:srgbClr val="000000"/><a:srgbClr val="FFFFFF"/></a:buClr>',
        '<a:buClrTx><a:buNone/></a:buClrTx>',
        '<a:buSzPct/>',
        '<a:buSzPts/>',
        '<a:buSzPts val="99"/>',
        '<a:buSzPts val="400001"/>',
        ...['24999', '400001', '24%', '401%', '125.5%', ' 125%', '+25%', '25.0'].map(
            (v) => `<a:buSzPct val="${v}"/>`,
        ),
        '<a:buFont/>',
        '<a:buFont typeface="A" charset="128"/>',
        '<a:buFontTx><a:buFont typeface="B"/></a:buFontTx>',
        '<a:buChar/>',
        '<a:buNone><a:buChar char="a"/></a:buNone>',
        '<a:buAutoNum/>',
        '<a:buAutoNum type="ArabicPeriod"/>',
        ...['0', '32768', '1.2'].map((v) => `<a:buAutoNum type="arabicPeriod" startAt="${v}"/>`),
        '<a:buBlip/>',
        '<a:buBlip><x:blip/></a:buBlip>',
        '<a:buBlip><a:blip/><a:blip/></a:buBlip>',
        '<a:buBlip><a:blip cstate="bad"/></a:buBlip>',
        '<a:buBlip><a:blipFill/></a:buBlip>',
        '<a:buSzTx/><a:buSzPts val="200"/>',
        '<a:buFontTx/><a:buClrTx/>',
        '<a:buChar char="a"/><a:buNone/>',
    ])('拒绝非法项目符号声明 %s', (s) => {
        expect(() => props(s)).toThrowError(invalid);
    });
});
