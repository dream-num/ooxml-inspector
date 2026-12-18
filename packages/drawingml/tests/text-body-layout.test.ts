import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import { readDrawingTextBody } from '../src/main/text-body.js';

function layout(attrs = '', content = '', ns: string = DRAWINGML_MAIN_NS) {
    return readXml(
        `<x:txPr xmlns:x="urn:host" xmlns:a="${ns}"><a:bodyPr ${attrs}>${content}</a:bodyPr><a:p/></x:txPr>`,
        (r) => {
            r.readRoot();
            return readDrawingTextBody(r, ns, 'INVALID_CHART', '/chart.xml').bodyPr;
        },
    );
}

describe('文本框布局声明', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])('保留边距、方向、列和开关 %s', (ns) => {
        const result = layout(
            `vert=" vert270 " horzOverflow="overflow" vertOverflow="ellipsis"
  lIns="-2147483648" rIns="2147483647" tIns="-1.5pt" bIns="0"
  numCol="16" spcCol="2147483647" spcFirstLastPara="1" forceAA="true" fromWordArt="false" upright="0" compatLnSpc="1"`,
            '<x:spAutoFit/><a:normAutofit fontScale="85.125%" lnSpcReduction="0%"/><a:extLst><a:ext uri="other"><x:item/></a:ext></a:extLst>',
            ns,
        );
        expect(result).toMatchObject({
            vert: 'vert270',
            horzOverflow: 'overflow',
            vertOverflow: 'ellipsis',
            lIns: -2147483648,
            rIns: 2147483647,
            tIns: '-1.5pt',
            bIns: 0,
            numCol: 16,
            spcCol: 2147483647,
            spcFirstLastPara: true,
            forceAA: true,
            fromWordArt: false,
            upright: false,
            compatLnSpc: true,
            autofit: { type: 'normAutofit', fontScale: 85125, lnSpcReduction: 0 },
            extLst: [{ type: 'unknown', uri: 'other' }],
        });
        expect(result.extLst[0]?.node.child('item', 'urn:host')).toBeDefined();
    });
    it('省略、禁止、调整形状和缩小字体独立保留', () => {
        expect(layout()).toMatchObject({
            autofit: undefined,
            lIns: undefined,
            numCol: undefined,
            spcCol: undefined,
            upright: undefined,
            extLst: [],
        });
        expect(layout('numCol="1" spcCol="0"', '<a:noAutofit/>')).toMatchObject({
            numCol: 1,
            spcCol: 0,
            autofit: { type: 'noAutofit' },
        });
        expect(layout('', '<a:spAutoFit/>').autofit).toStrictEqual({ type: 'spAutoFit' });
        expect(layout('', '<a:normAutofit/>').autofit).toStrictEqual({
            type: 'normAutofit',
            fontScale: undefined,
            lnSpcReduction: undefined,
        });
    });
    it.each([
        [1000, 0],
        [100000, 13200000],
    ])('Transitional 整数边界 %i、%i', (fontScale, lnSpcReduction) => {
        expect(
            layout(
                '',
                `<a:normAutofit fontScale="${fontScale}" lnSpcReduction="${lnSpcReduction}"/>`,
            ).autofit,
        ).toEqual({ type: 'normAutofit', fontScale, lnSpcReduction });
    });
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '百分数字符串不套用整数分支的界限 %s',
        (ns) => {
            expect(
                layout('', '<a:normAutofit fontScale="0.5%" lnSpcReduction="1.2345%"/>', ns)
                    .autofit,
            ).toEqual({ type: 'normAutofit', fontScale: 500, lnSpcReduction: 1234.5 });
        },
    );

    it('Strict 只接受百分数字符串', () => {
        expect(() =>
            layout('', '<a:normAutofit fontScale="90000"/>', DRAWINGML_MAIN_STRICT_NS),
        ).toThrow();
        expect(() =>
            layout('', '<a:normAutofit lnSpcReduction="0"/>', DRAWINGML_MAIN_STRICT_NS),
        ).toThrow();
    });
    it.each([
        'vert="invalid"',
        'vertOverflow="visible"',
        'horzOverflow="ellipsis"',
        'lIns="-2147483649"',
        'tIns="2147483648"',
        'rIns="1px"',
        'bIns="3.5"',
        'numCol="0"',
        'numCol="17"',
        'spcCol="-1"',
        'spcCol="2147483648"',
        'spcCol="2pt"',
        'forceAA="2"',
        'spcFirstLastPara="yes"',
        'fromWordArt=""',
        'upright="no"',
        'compatLnSpc="True"',
    ])('拒绝非法属性 %s', (attrs) => {
        expect(() => layout(attrs)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
    it.each([
        '<a:noAutofit/><a:spAutoFit/>',
        '<a:normAutofit/><a:normAutofit/>',
        '<a:scene3d/><a:spAutoFit/>',
        '<a:sp3d/><a:flatTx/>',
        '<a:extLst/><a:noAutofit/>',
        '<a:other/>',
        '<a:extLst><a:ext/></a:extLst>',
        '<a:noAutofit><a:x/></a:noAutofit>',
        '<a:spAutoFit><a:x/></a:spAutoFit>',
        '<a:normAutofit fontScale="999"/>',
        '<a:normAutofit fontScale="100001"/>',
        '<a:normAutofit lnSpcReduction="-1"/>',
        '<a:normAutofit lnSpcReduction="13200001"/>',
        '<a:normAutofit fontScale="12.5"/>',
    ])('拒绝非法子元素 %s', (content) => {
        expect(() => layout('', content)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});
