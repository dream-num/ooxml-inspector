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

describe('文本框的场景与三维文字选择', () => {
    const scene =
        '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>';
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '保留场景、三维轮廓和独立坐标，不补默认值 %s',
        (ns) => {
            const body = layout(
                '',
                `<a:spAutoFit/>${scene}<a:sp3d contourW="12700"><a:bevelT/></a:sp3d><a:extLst/>`,
                ns,
            );
            expect(body).toMatchObject({
                autofit: { type: 'spAutoFit' },
                scene3d: {
                    camera: { prst: 'orthographicFront' },
                    lightRig: { rig: 'threePt', dir: 't' },
                },
                sp3d: { contourW: 12700, bevelT: { w: undefined } },
                flatTx: undefined,
            });
            expect(layout('', '<a:sp3d z="1pt"/>', ns)).toMatchObject({
                scene3d: undefined,
                sp3d: { z: '1pt' },
            });
            expect(layout('', scene, ns)).toMatchObject({ sp3d: undefined, flatTx: undefined });
            expect(layout('', `${scene}<a:flatTx/>`, ns).flatTx).toStrictEqual({ z: undefined });
            expect(layout('', '<a:flatTx z="0"/>', ns).flatTx).toEqual({ z: 0 });
            expect(layout('', '<a:flatTx z="-1.25mm"/>', ns).flatTx).toEqual({ z: '-1.25mm' });
            expect(layout('', '<a:flatTx z="27273042316900"/>', ns).flatTx).toEqual({
                z: 27273042316900,
            });
        },
    );
    it.each([
        '<a:flatTx z="27273042316901"/>',
        '<a:flatTx z="bad"/>',
        '<a:flatTx><a:sp3d/></a:flatTx>',
        '<a:flatTx/><a:sp3d/>',
        '<a:sp3d contourW="-1"/>',
        '<a:scene3d/>',
        `<a:sp3d/>${scene}`,
    ])('按图表错误路径拒绝非法三维声明 %s', (content) => {
        expect(() => layout('', content)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});

describe('预设文字变形', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '区分省略、无变形和显式空调整列表 %s',
        (ns) => {
            expect(layout('', '', ns).prstTxWarp).toBeUndefined();
            expect(layout('', '<a:prstTxWarp prst="textNoShape"/>', ns).prstTxWarp).toStrictEqual({
                prst: 'textNoShape',
                avLst: undefined,
            });
            expect(
                layout('', '<a:prstTxWarp prst="textPlain"><a:avLst/></a:prstTxWarp>', ns)
                    .prstTxWarp,
            ).toStrictEqual({ prst: 'textPlain', avLst: [] });
            const p = layout(
                '',
                '<a:prstTxWarp prst=" textArchUp "><a:avLst><a:gd name=" adj " fmla="val 10800000"/><a:gd name="adj" fmla=" val  1 "/></a:avLst></a:prstTxWarp><a:noAutofit/>',
                ns,
            );
            expect(p.prstTxWarp).toStrictEqual({
                prst: 'textArchUp',
                avLst: [
                    { name: 'adj', fmla: 'val 10800000' },
                    { name: 'adj', fmla: ' val  1 ' },
                ],
            });
            expect(p.autofit?.type).toBe('noAutofit');
        },
    );
    const noShape = '<a:prstTxWarp prst="textNoShape"/>';
    it.each([
        '<a:prstTxWarp/>',
        '<a:prstTxWarp prst="rect"/>',
        noShape + noShape,
        `<a:noAutofit/>${noShape}`,
        ...[
            '<a:avLst/><a:avLst/>',
            '<a:gdLst/>',
            '<a:avLst><a:gd name="adj"/></a:avLst>',
            '<a:avLst><a:gd fmla="val 1"/></a:avLst>',
        ].map((body) => `<a:prstTxWarp prst="textWave1">${body}</a:prstTxWarp>`),
    ])('拒绝非法变形声明 %#', (content) => {
        expect(() => layout('', content)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});
