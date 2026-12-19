import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { expect, it } from 'vitest';
import { parseSlideLayoutPart } from '../../../src/parts/slide-layout/index.js';
import { parseSlideMasterPart } from '../../../src/parts/slide-master/index.js';
import { parseSlidePart } from '../../../src/parts/slide/index.js';
import { canvas, part, requiredMaster, xml } from '../layout-master.js';

function timing(body: string) {
    return `<p:timing><p:tnLst>${body}</p:tnLst></p:timing>`;
}
function parse(body: string, strict = false) {
    return parseSlidePart(part(xml('sld', canvas + timing(body), '', strict))).timing?.tnLst;
}
function par(body = '', attrs = '') {
    return `<p:par><p:cTn ${attrs}>${body}</p:cTn></p:par>`;
}
function nested(n: number) {
    return Array.from({ length: n - 1 }).reduce<string>(
        (s) => par(`<p:childTnLst>${s}</p:childTnLst>`),
        par(),
    );
}
function target(body: string) {
    return `<p:tgtEl>${body}</p:tgtEl>`;
}
function behavior(body: string, kind = 'set') {
    return `<p:${kind}><p:cBhvr additive="sum" xfrmType="pt" override="normal" accumulate="always" from="" to="2" by="1" rctx=" x "><p:cTn/>${target(body)}<p:attrNameLst><p:attrName>style.visibility</p:attrName><p:attrName/></p:attrNameLst></p:cBhvr></p:${kind}>`;
}
const slide = '<p:sldTgt/>';
const shape = (body: string) => `<p:spTgt spid="5">${body}</p:spTgt>`;
it.each([true, false])('三种宿主按顺序保留开始、结束、同步和迭代，Strict=%s', (strict) => {
    const body = par(
        `<p:stCondLst><p:cond delay="indefinite" evt="onClick"><p:tn val="4294967295"/></p:cond></p:stCondLst>
 <p:endCondLst><p:cond delay="0"><p:rtn val="last"/></p:cond></p:endCondLst>
 <p:endSync>${target(slide)}</p:endSync><p:iterate type="lt" backwards="false"><p:tmPct val="150%"/></p:iterate>
 <p:childTnLst><p:seq concurrent="true" prevAc="skipTimed" nextAc="seek"><p:cTn/><p:prevCondLst><p:cond evt="onPrev"/></p:prevCondLst><p:nextCondLst><p:cond evt="onNext"/></p:nextCondLst></p:seq></p:childTnLst>
 <p:subTnLst><p:excl><p:cTn/></p:excl></p:subTnLst>`,
        `id="0" dur="0" repeatDur="indefinite" repeatCount="2500" presetID="-1" presetSubtype="2" presetClass="entr" spd="${strict ? '-50%' : '-50000'}" accel="100%" decel="0%" tmFilter="" evtFilter=" x " grpId="0" bldLvl="-1" display="0" nodePh="1" autoRev="true" restart="never" masterRel="sameClick" syncBehavior="locked" fill="freeze" nodeType="tmRoot" afterEffect="0"`,
    );
    const expected = [
        {
            type: 'par',
            cTn: {
                id: 0,
                dur: 0,
                repeatDur: 'indefinite',
                repeatCount: 2500,
                presetID: -1,
                presetSubtype: 2,
                presetClass: 'entr',
                spd: -50000,
                accel: 100000,
                decel: 0,
                tmFilter: '',
                evtFilter: ' x ',
                grpId: 0,
                bldLvl: -1,
                display: false,
                nodePh: true,
                autoRev: true,
                restart: 'never',
                masterRel: 'sameClick',
                syncBehavior: 'locked',
                fill: 'freeze',
                nodeType: 'tmRoot',
                afterEffect: false,
                stCondLst: [
                    {
                        delay: 'indefinite',
                        evt: 'onClick',
                        trigger: { type: 'tn', val: 4294967295 },
                    },
                ],
                endCondLst: [{ delay: 0, trigger: { type: 'rtn', val: 'last' } }],
                endSync: { trigger: { type: 'tgtEl', target: { type: 'sldTgt' } } },
                iterate: { type: 'lt', backwards: false, interval: { type: 'tmPct', val: 150000 } },
                childTnLst: [
                    {
                        type: 'seq',
                        concurrent: true,
                        prevAc: 'skipTimed',
                        nextAc: 'seek',
                        prevCondLst: [{ evt: 'onPrev' }],
                        nextCondLst: [{ evt: 'onNext' }],
                    },
                ],
                subTnLst: [
                    { type: 'excl', cTn: { id: undefined, dur: undefined, autoRev: undefined } },
                ],
            },
        },
    ];
    expect(parse(body, strict)).toMatchObject(expected);
    expect(
        parseSlideLayoutPart(part(xml('sldLayout', canvas + timing(body), '', strict))).timing
            ?.tnLst,
    ).toMatchObject(expected);
    expect(
        parseSlideMasterPart(part(xml('sldMaster', requiredMaster + timing(body), '', strict)))
            .timing?.tnLst,
    ).toMatchObject(expected);
});
it.each(['anim', 'animClr', 'animEffect', 'animMotion', 'animRot', 'animScale', 'cmd', 'set'])(
    '保留 %s 的公共行为',
    (kind) => {
        expect(
            parse(behavior(shape('<p:txEl><p:charRg st="1" end="2"/></p:txEl>'), kind)),
        ).toMatchObject([
            {
                type: kind,
                cBhvr: {
                    additive: 'sum',
                    xfrmType: 'pt',
                    override: 'normal',
                    accumulate: 'always',
                    from: '',
                    to: '2',
                    by: '1',
                    rctx: ' x ',
                    attrNameLst: ['style.visibility', ''],
                    tgtEl: {
                        type: 'spTgt',
                        spid: 5,
                        target: { type: 'txEl', range: { type: 'charRg', st: 1, end: 2 } },
                    },
                },
            },
        ]);
    },
);
it.each([
    ['<p:bg/>', { type: 'bg' }],
    ['<p:txEl/>', { type: 'txEl', range: undefined }],
    ['<p:subSp spid=" a  b "/>', { type: 'subSp', spid: 'a b' }],
    [
        '<p:oleChartEl type="ptInSeries" lvl="0"/>',
        { type: 'oleChartEl', chartType: 'ptInSeries', lvl: 0 },
    ],
    [
        '<p:graphicEl><a:chart bldStep="series" seriesIdx="-1"/></p:graphicEl>',
        { type: 'graphicEl', value: { type: 'chart', bldStep: 'series', seriesIdx: -1 } },
    ],
    [
        '<p:graphicEl><a:dgm bldStep="sp"/></p:graphicEl>',
        { type: 'graphicEl', value: { type: 'dgm', bldStep: 'sp' } },
    ],
] as const)('不解引用形状内部目标 %s', (body, value) => {
    expect(parse(behavior(shape(body)))).toMatchObject([{ cBhvr: { tgtEl: { target: value } } }]);
});
it.each([false, true])('保留音视频及关系命名空间 Strict=%s', (strict) => {
    const sound = target('<p:sndTgt r:embed="rId1" name=""/>');
    expect(
        parse(
            `<p:audio isNarration="1"><p:cMediaNode vol="25%" numSld="0" mute="false" showWhenStopped="1"><p:cTn/>${sound}</p:cMediaNode></p:audio><p:video fullScrn="0"><p:cMediaNode><p:cTn/>${target('<p:inkTgt spid="ink"/>')}</p:cMediaNode></p:video>`,
            strict,
        ),
    ).toMatchObject([
        {
            type: 'audio',
            isNarration: true,
            cMediaNode: {
                vol: 25000,
                numSld: 0,
                mute: false,
                showWhenStopped: true,
                tgtEl: { type: 'sndTgt', embed: 'rId1', name: '' },
            },
        },
        {
            type: 'video',
            fullScrn: false,
            cMediaNode: { vol: undefined, tgtEl: { type: 'inkTgt', spid: 'ink' } },
        },
    ]);
});
it('兼容分支区分空回退，不按能力筛选', () => {
    const mc = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a">${par('<p:iterate><p:tmAbs val="indefinite"/></p:iterate>')}</mc:Choice><mc:Fallback/></mc:AlternateContent>`;
    expect(parse(mc)).toMatchObject([
        {
            type: 'alternateContent',
            choices: [
                {
                    requires: 'a',
                    nodes: [
                        {
                            type: 'par',
                            cTn: { iterate: { interval: { type: 'tmAbs', val: 'indefinite' } } },
                        },
                    ],
                },
            ],
            fallback: { nodes: [] },
        },
    ]);
});
const invalid = expect.objectContaining({ code: 'INVALID_SLIDE', path: '/test.xml' });
it('限制递归深度', () => {
    expect(parse(nested(32))).toHaveLength(1);
    expect(() => parse(nested(33))).toThrow(invalid);
});
it.each([
    '',
    '<p:unknown/>',
    '<p:par/>',
    '<p:set/>',
    '<p:audio/>',
    '<p:seq><p:prevCondLst/></p:seq>',
    par('', 'id="-1"'),
    par('', 'dur="4294967296"'),
    par('', 'presetID="2147483648"'),
    par('', 'nodeType="other"'),
    par('<p:childTnLst/>'),
    par('<p:iterate/>'),
    par('<p:iterate><p:tmAbs val="0"/><p:tmPct val="1%"/></p:iterate>'),
    par('<p:stCondLst/>'),
    par('<p:endSync><p:tn val="1"/><p:rtn val="all"/></p:endSync>'),
    par('<p:endSync/><p:stCondLst><p:cond/></p:stCondLst>'),
    behavior(''),
    behavior(slide + slide),
    behavior('<p:sndTgt/>'),
    behavior(shape('<p:txEl><p:pRg st="1"/></p:txEl>')),
    behavior(shape('<p:bg/><p:txEl/>')),
    behavior(slide).replace('style.visibility', '<p:bad/>'),
])('拒绝非法节点 %#', (body) => {
    expect(() => parse(body)).toThrow(invalid);
});
it.each([
    par('', 'spd="20"'),
    par('', 'accel="101%"'),
    behavior(shape('<p:graphicEl><a:chart/></p:graphicEl>')),
])('包装底层错误 %#', (body) => {
    expect(() => parse(body, true)).toThrow(
        expect.objectContaining({
            code: 'INVALID_SLIDE',
            path: '/test.xml',
            cause: expect.any(DrawingMlError),
        }),
    );
});
