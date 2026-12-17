import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import { drawingTextBodyToPlainText, readDrawingTextBody } from '../src/main/text-body.js';

function body(content: string, ns: string = DRAWINGML_MAIN_NS) {
    return readXml(
        `<x:txPr xmlns:x="urn:host" xmlns:a="${ns}"><a:bodyPr/><a:p>${content}</a:p></x:txPr>`,
        (r) => {
            r.readRoot();
            return readDrawingTextBody(r, ns, 'INVALID_CHART', '/chart.xml');
        },
    );
}

function props(attrs = '', children = '', ns: string = DRAWINGML_MAIN_NS) {
    return body(`<a:pPr ${attrs}>${children}</a:pPr>`, ns).paragraphs[0]?.pPr;
}

const invalid = expect.objectContaining({
    name: 'DrawingMlError',
    code: 'INVALID_CHART',
    path: '/chart.xml',
});

describe('绘图文本段落布局', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '分别保留段落与域内的布局声明 %s',
        (ns) => {
            const t = body(
                `<a:pPr marL="0" marR="51206400" indent="-51206400" defTabSz="36pt"
            eaLnBrk="false" fontAlgn=" base " latinLnBrk="1" hangingPunct="true">
          <a:lnSpc><a:spcPct val="125.0009%"/></a:lnSpc>
          <a:spcBef><a:spcPts val=" 158400 "/></a:spcBef>
          <a:spcAft><a:spcPts val="0"/></a:spcAft>
          <a:buNone/><a:tabLst><a:tab pos="914400" algn="dec"/><a:tab pos="-1.5cm" algn=" ctr "/><a:tab/></a:tabLst>
          <a:defRPr spc="100"/><a:extLst><a:ext uri="end"/></a:extLst>
        </a:pPr><a:r><a:t>A</a:t></a:r>
        <a:fld id="{11111111-1111-1111-1111-111111111111}"><a:pPr marL="51206400" indent="51206400" fontAlgn="b">
          <a:lnSpc><a:spcPts val="1825"/></a:lnSpc><a:tabLst/>
        </a:pPr><a:t>B</a:t></a:fld>`,
                ns,
            );
            const p = t.paragraphs[0];
            expect(p?.pPr).toMatchObject({
                marL: 0,
                marR: 51206400,
                indent: -51206400,
                defTabSz: '36pt',
                eaLnBrk: false,
                fontAlgn: 'base',
                latinLnBrk: true,
                hangingPunct: true,
                lnSpc: { type: 'spcPct', val: 125000.9 },
                spcBef: { type: 'spcPts', val: 158400 },
                spcAft: { type: 'spcPts', val: 0 },
                tabLst: [
                    { pos: 914400, algn: 'dec' },
                    { pos: '-1.5cm', algn: 'ctr' },
                    { pos: undefined, algn: undefined },
                ],
                defRPr: { spc: 100 },
                extLst: [{ uri: 'end' }],
            });
            expect(p?.runs[1]).toMatchObject({
                type: 'fld',
                pPr: {
                    marL: 51206400,
                    marR: undefined,
                    indent: 51206400,
                    fontAlgn: 'b',
                    lnSpc: { type: 'spcPts', val: 1825 },
                    spcBef: undefined,
                    tabLst: [],
                },
            });
            expect(drawingTextBodyToPlainText(t)).toBe('AB');
        },
    );
    it('省略时不补值，跳过外部命名空间的同名元素', () => {
        expect(props('', '<x:lnSpc/><x:tabLst/>')).toMatchObject({
            marL: undefined,
            marR: undefined,
            indent: undefined,
            defTabSz: undefined,
            eaLnBrk: undefined,
            fontAlgn: undefined,
            latinLnBrk: undefined,
            hangingPunct: undefined,
            lnSpc: undefined,
            spcBef: undefined,
            spcAft: undefined,
            tabLst: undefined,
        });
        expect(
            props(
                '',
                '<a:spcAft><x:spcPts/><a:spcPct val="0"/></a:spcAft><a:tabLst><x:tab/></a:tabLst>',
            ),
        ).toMatchObject({
            spcAft: { type: 'spcPct', val: 0 },
            tabLst: [],
        });
    });
    it('Transitional 的百分比整数受限，带百分号的分支使用独立词法', () => {
        const pct = (val: string) => `<a:lnSpc><a:spcPct val="${val}"/></a:lnSpc>`;
        expect(props('', pct('13200000'))?.lnSpc).toEqual({ type: 'spcPct', val: 13200000 });
        expect(() => props('', pct('125000'), DRAWINGML_MAIN_STRICT_NS)).toThrowError(invalid);
        for (const ns of [DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS]) {
            expect(props('', pct('-1%'), ns)?.lnSpc?.val).toBe(-1000);
            expect(props('', pct('13201%'), ns)?.lnSpc?.val).toBe(13201000);
        }
    });
    it('制表位数量超限时保留原因和部件路径', () => {
        expect(() => props('', `<a:tabLst>${'<a:tab/>'.repeat(33)}</a:tabLst>`)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_CHART',
                path: '/chart.xml',
                message: expect.stringContaining('32 tab stops'),
            }),
        );
    });

    it('保留边界坐标、重复位置和最多 32 个制表位', () => {
        const tabs = '<a:tab pos="-2147483648" algn="r"/><a:tab pos="2147483647" algn="l"/>';
        const p = props('defTabSz="0"', `<a:tabLst>${tabs.repeat(16)}</a:tabLst>`);
        expect(p?.defTabSz).toBe(0);
        expect(p?.tabLst).toHaveLength(32);
        expect(p?.tabLst?.slice(-2)).toStrictEqual([
            { pos: -2147483648, algn: 'r' },
            { pos: 2147483647, algn: 'l' },
        ]);
    });
    it.each([
        'marL="-1"',
        'marR="51206401"',
        'marL="1pt"',
        'indent="-51206401"',
        'indent="51206401"',
        'defTabSz="2147483648"',
        'defTabSz="1px"',
        'fontAlgn="center"',
        'eaLnBrk="yes"',
        'latinLnBrk="on"',
        'hangingPunct="2"',
    ])('拒绝非法属性 %s', (attr) => {
        expect(() => props(attr)).toThrowError(invalid);
    });
    it.each([
        '<a:lnSpc/>',
        '<a:spcBef><x:spcPts/></a:spcBef>',
        '<a:lnSpc><a:spcPts/></a:lnSpc>',
        '<a:lnSpc><a:spcPct val="1"/><a:spcPts val="0"/></a:lnSpc>',
        '<a:lnSpc><a:spcPct val="1"/><a:spcPct val="2"/></a:lnSpc>',
        '<a:spcAft><a:spcPts val="1"><a:tab/></a:spcPts></a:spcAft>',
        '<a:spcBef><a:spc val="0"/></a:spcBef>',
        ...['-1', '158401', '1pt', '1.5'].map((v) => `<a:spcBef><a:spcPts val="${v}"/></a:spcBef>`),
        ...['-1', '13200001', '1.25', ' 50% '].map(
            (v) => `<a:lnSpc><a:spcPct val="${v}"/></a:lnSpc>`,
        ),
        '<a:tabLst/><a:spcAft><a:spcPts val="0"/></a:spcAft>',
        '<a:tabLst/><a:tabLst/>',
        '<a:tabLst><a:tab algn="just"/></a:tabLst>',
        '<a:tabLst><a:tab pos="-2147483649"/></a:tabLst>',
        '<a:tabLst><a:tab><a:tab/></a:tab></a:tabLst>',
        '<a:tabLst><a:br/></a:tabLst>',
    ])('拒绝非法间距或制表位 %s', (children) => {
        expect(() => props('', children)).toThrowError(invalid);
    });
});
