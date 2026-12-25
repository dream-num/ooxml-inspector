import { PartParseContext } from '@ooxml-inspector/drawingml';
import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { readParagraph } from '../../src/parts/shared/paragraph.js';
import { readRun } from '../../src/parts/shared/run.js';
import { office, strictOffice, strictWord, word } from '../package.js';

const partPath = '/word/header2.xml';
const error = expect.objectContaining({
    name: 'DocxError',
    code: 'INVALID_HEADER',
    path: partPath,
});

function host(ns: string) {
    const isStrict = ns === strictWord;
    return {
        ns,
        isStrict,
        relNs: (isStrict ? strictOffice : office).slice(0, -'/officeDocument'.length),
        partPath,
        ctx: new PartParseContext(partPath),
        errorCode: 'INVALID_HEADER' as const,
    };
}

function paragraph(children: string, ns = word) {
    const context = host(ns);
    return readXml(`<w:p xmlns:w="${ns}" xmlns:rel="${context.relNs}">${children}</w:p>`, (r) => {
        return readParagraph(r, context, r.readRoot());
    });
}

function run(children: string, ns = word) {
    return readXml(`<w:r xmlns:w="${ns}" xml:space="preserve">${children}</w:r>`, (r) => {
        r.readRoot();
        return readRun(r, host(ns));
    });
}

describe('共享文本片段', () => {
    it('只取当前 xml:space，保留文本、CDATA、实体和特殊字符的顺序', () => {
        const result = run(`<w:t> A&amp;<![CDATA[B]]> </w:t><w:t xml:space="preserve"> </w:t>
            <w:tab/><w:br/><w:br w:type="page"/><w:br w:type="textWrapping" w:clear="all"/>
            <w:cr/><w:noBreakHyphen/><w:softHyphen/><w:sym w:font="Symbol" w:char="00aF"/>
            <w:sym/><w:t xml:space="default"/>`);
        expect(result.rPr).toBeUndefined();
        expect(result.content).toStrictEqual([
            { type: 'text', text: ' A&B ', preserveSpace: undefined },
            { type: 'text', text: ' ', preserveSpace: true },
            { type: 'tab' },
            { type: 'break', breakType: undefined, clear: undefined },
            { type: 'break', breakType: 'page', clear: undefined },
            { type: 'break', breakType: 'textWrapping', clear: 'all' },
            { type: 'carriageReturn' },
            { type: 'noBreakHyphen' },
            { type: 'softHyphen' },
            { type: 'symbol', font: 'Symbol', char: '00aF' },
            { type: 'symbol', font: undefined, char: undefined },
            { type: 'text', text: '', preserveSpace: false },
        ]);
    });

    it.each([word, strictWord])('不求值、配对或合并复杂域及指令文本 %s', (ns) => {
        expect(
            run(
                `<w:fldChar w:fldCharType="begin" w:dirty="0" w:fldLock="1"><w:ffData/></w:fldChar>
            <w:instrText xml:space="preserve"> PAGE </w:instrText><w:instrText xml:space="default">x</w:instrText>
            <w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="end" w:dirty="true"/>
            <w:instrText/>`,
                ns,
            ).content,
        ).toStrictEqual([
            { type: 'fieldChar', fldCharType: 'begin', dirty: false, fldLock: true },
            { type: 'instrText', text: ' PAGE ', preserveSpace: true },
            { type: 'instrText', text: 'x', preserveSpace: false },
            { type: 'fieldChar', fldCharType: 'separate', dirty: undefined, fldLock: undefined },
            { type: 'text', text: '1', preserveSpace: undefined },
            { type: 'fieldChar', fldCharType: 'end', dirty: true, fldLock: undefined },
            { type: 'instrText', text: '', preserveSpace: undefined },
        ]);
    });

    it('读取全部片段直接属性，保留字号单位和主题色字面量', () => {
        const props = run(`<w:rPr>
            <w:rStyle w:val="Strong"/><w:rFonts w:ascii="A" w:hAnsi="B" w:eastAsia="宋体" w:cs="C" w:hint="eastAsia"/>
            <w:b/><w:bCs w:val="off"/><w:i w:val="on"/><w:iCs w:val="0"/><w:caps w:val="false"/>
            <w:smallCaps w:val="true"/><w:strike w:val="1"/><w:dstrike w:val="0"/><w:vanish/><w:noProof/>
            <w:color w:val="aBcD01" w:themeColor="accent3" w:themeTint="0a" w:themeShade="EF"/>
            <w:spacing w:val="-30"/><w:sz w:val="12pt"/><w:szCs w:val="28"/>
            <w:highlight w:val="darkGreen"/><w:u w:val="wavyDouble" w:color="auto" w:themeColor="text1" w:themeTint="ff" w:themeShade="00"/>
            <w:shd w:val="pct25" w:color="auto" w:themeColor="accent1" w:themeTint="12" w:themeShade="Ab"
                w:fill="abc123" w:themeFill="background2" w:themeFillTint="02" w:themeFillShade="a0"/>
            <w:vertAlign w:val="superscript"/><w:lang w:val="zh-CN"/>
        </w:rPr>`).rPr;
        expect(props).toStrictEqual({
            rStyle: 'Strong',
            rFonts: { ascii: 'A', hAnsi: 'B', eastAsia: '宋体', cs: 'C', hint: 'eastAsia' },
            b: true,
            bCs: false,
            i: true,
            iCs: false,
            caps: false,
            smallCaps: true,
            strike: true,
            dstrike: false,
            vanish: true,
            noProof: true,
            color: { val: 'aBcD01', themeColor: 'accent3', themeTint: '0a', themeShade: 'EF' },
            spacing: -30,
            sz: '12pt',
            szCs: 28,
            highlight: 'darkGreen',
            u: {
                val: 'wavyDouble',
                color: 'auto',
                themeColor: 'text1',
                themeTint: 'ff',
                themeShade: '00',
            },
            shd: {
                val: 'pct25',
                color: 'auto',
                themeColor: 'accent1',
                themeTint: '12',
                themeShade: 'Ab',
                fill: 'abc123',
                themeFill: 'background2',
                themeFillTint: '02',
                themeFillShade: 'a0',
            },
            vertAlign: 'superscript',
        });
    });

    it('空属性容器、空字体和空下划线不补默认值', () => {
        const props = run('<w:rPr/>').rPr;
        expect(props).toBeDefined();
        expect(props).toStrictEqual({
            rStyle: undefined,
            rFonts: undefined,
            b: undefined,
            bCs: undefined,
            i: undefined,
            iCs: undefined,
            caps: undefined,
            smallCaps: undefined,
            strike: undefined,
            dstrike: undefined,
            vanish: undefined,
            noProof: undefined,
            color: undefined,
            spacing: undefined,
            sz: undefined,
            szCs: undefined,
            highlight: undefined,
            u: undefined,
            shd: undefined,
            vertAlign: undefined,
        });
        const explicit = run('<w:rPr><w:u/><w:rFonts/><w:b w:val="0"/></w:rPr>').rPr;
        expect(explicit?.u).toStrictEqual({
            val: undefined,
            color: undefined,
            themeColor: undefined,
            themeTint: undefined,
            themeShade: undefined,
        });
        expect(explicit?.rFonts).toStrictEqual({
            ascii: undefined,
            hAnsi: undefined,
            eastAsia: undefined,
            cs: undefined,
            hint: undefined,
        });
        expect(explicit?.b).toBe(false);
    });

    it.each([
        '<w:t/><w:rPr/>',
        '<w:drawing/><w:rPr/>',
        '<w:rPr/><w:rPr/>',
        '<w:p/>',
        '<w:fldChar/>',
        '<w:fldChar w:fldCharType="start"/>',
        '<w:fldChar w:fldCharType="begin" w:dirty=""/>',
        '<w:fldChar w:fldCharType="begin"><w:ffData/><w:fldData/></w:fldChar>',
        '<w:t xml:space="trim"/>',
        '<w:t><w:t/></w:t>',
        '<w:instrText><w:tab/></w:instrText>',
        '<w:br w:type="line"/>',
        '<w:br w:clear="both"/>',
        '<w:sym w:char="0A"/>',
    ])('按宿主错误码拒绝非法片段 %s', (xml) => expect(() => run(xml)).toThrowError(error));

    it.each([
        '<w:b w:val="maybe"/>',
        '<w:b w:val="0"/><w:b/>',
        '<w:rStyle/>',
        '<w:rFonts w:hint="latin"/>',
        '<w:color/>',
        '<w:color w:val="123"/>',
        '<w:spacing w:val="2.5"/>',
        '<w:sz w:val="-1"/>',
        '<w:szCs/>',
        '<w:highlight w:val="orange"/>',
        '<w:u w:val="bad"/>',
        '<w:u w:themeShade="FFF"/>',
        '<w:shd/>',
        '<w:shd w:val="clear" w:themeFill="accent7"/>',
        '<w:vertAlign w:val="super"/>',
    ])('拒绝非法片段属性 %s', (xml) =>
        expect(() => run(`<w:rPr>${xml}</w:rPr>`)).toThrowError(error),
    );
});

describe('共享段落', () => {
    it('按序读取段落属性、边框、制表位和段落标记属性', () => {
        const pPr = paragraph(`<w:pPr>
            <w:pStyle w:val="Heading1"/><w:keepNext/><w:keepLines w:val="0"/><w:pageBreakBefore w:val="on"/>
            <w:framePr/><w:widowControl w:val="off"/><w:numPr><w:ilvl w:val="2"/><w:numId w:val="0"/></w:numPr>
            <w:suppressLineNumbers/><w:pBdr><w:top w:val="single" w:sz="12" w:space="3" w:color="00aBcD"/>
            <w:left w:val="none"/><w:bottom w:val="double"/><w:right w:val="dotted"/><w:between w:val="nil"/><w:bar w:val="wave"/></w:pBdr>
            <w:shd w:val="clear" w:fill="auto" w:themeFill="accent2" w:themeFillTint="0C"/>
            <w:tabs><w:tab w:val="left" w:pos="720" w:leader="dot"/><w:tab w:val="end" w:pos="-1cm"/></w:tabs>
            <w:bidi/><w:spacing w:before="0" w:after="6pt" w:line="-240" w:lineRule="exact" w:beforeAutospacing="1" w:afterAutospacing="false"/>
            <w:ind w:left="-80" w:right="720" w:start="-1pt" w:end="0" w:hanging="360" w:firstLine="1cm"/>
            <w:jc w:val="right"/><w:outlineLvl w:val="0"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr>
            <w:sectPr/><w:pPrChange w:id="1"><w:pPr/></w:pPrChange>
        </w:pPr>`).pPr;
        const border = (val: string) => ({
            val,
            sz: undefined,
            space: undefined,
            color: undefined,
        });
        expect(pPr).toStrictEqual({
            pStyle: 'Heading1',
            keepNext: true,
            keepLines: false,
            pageBreakBefore: true,
            widowControl: false,
            numPr: { ilvl: 2, numId: 0 },
            suppressLineNumbers: true,
            pBdr: {
                top: { val: 'single', sz: 12, space: 3, color: '00aBcD' },
                left: border('none'),
                bottom: border('double'),
                right: border('dotted'),
                between: border('nil'),
                bar: border('wave'),
            },
            shd: {
                val: 'clear',
                fill: 'auto',
                themeFill: 'accent2',
                themeFillTint: '0C',
                color: undefined,
                themeColor: undefined,
                themeShade: undefined,
                themeTint: undefined,
                themeFillShade: undefined,
            },
            tabs: [
                { val: 'left', pos: 720, leader: 'dot' },
                { val: 'end', pos: '-1cm', leader: undefined },
            ],
            spacing: {
                before: 0,
                after: '6pt',
                line: -240,
                lineRule: 'exact',
                beforeAutospacing: true,
                afterAutospacing: false,
            },
            ind: { left: -80, right: 720, start: '-1pt', end: 0, hanging: 360, firstLine: '1cm' },
            jc: 'right',
            outlineLvl: 0,
            pPrChange: { id: '1', pPr: expect.objectContaining({ keepNext: undefined }) },
            sectPr: expect.objectContaining({ headerReferences: [], footerReferences: [] }),
            rPr: run('<w:rPr><w:b/><w:sz w:val="24"/></w:rPr>').rPr,
        });
    });

    it('区别省略和空段落属性，跳过未建模内容且不提升其后代', () => {
        expect(paragraph('')).toStrictEqual({ pPr: undefined, content: [] });
        const p =
            paragraph(`<w:pPr><w:wordWrap/></w:pPr><w:sdt><w:sdtContent><w:r/></w:sdtContent></w:sdt><w:ins w:id="1"><w:r/></w:ins>
            <w:del w:id="2"><w:r/></w:del><w:customXml/><w:proofErr/><w:r/>`);
        expect(p.pPr).toBeDefined();
        expect(p.pPr).toStrictEqual({
            pStyle: undefined,
            keepNext: undefined,
            keepLines: undefined,
            pageBreakBefore: undefined,
            widowControl: undefined,
            numPr: undefined,
            suppressLineNumbers: undefined,
            pBdr: undefined,
            shd: undefined,
            tabs: undefined,
            spacing: undefined,
            ind: undefined,
            jc: undefined,
            outlineLvl: undefined,
            sectPr: undefined,
            rPr: undefined,
        });
        const item = { type: 'run', run: { rPr: undefined, content: [] } };
        expect(p.content).toStrictEqual([
            { type: 'sdt', sdtPr: undefined, sdtEndPr: undefined, sdtContent: [item] },
            { type: 'ins', id: '1', content: [item] },
            { type: 'del', id: '2', content: [item] },
            item,
        ]);
        expect(
            paragraph('<w:pPr><w:numPr/><w:pBdr/><w:spacing/><w:ind/></w:pPr>').pPr,
        ).toMatchObject({
            numPr: { ilvl: undefined, numId: undefined },
            pBdr: { bar: undefined },
            spacing: { beforeAutospacing: undefined },
            ind: { start: undefined },
        });
    });

    it.each([word, strictWord])('按宿主命名空间递归读书签、超链接和简单域 %s', (ns) => {
        const p = paragraph(
            `<w:bookmarkStart w:id="9007199254740993" w:name="Here"/>
            <w:hyperlink rel:id="rId7" w:anchor="Here" w:tooltip="提示" w:tgtFrame="_blank" w:docLocation="A" w:history="0">
                <w:fldSimple w:instr=" PAGE " w:fldLock="false" w:dirty="true"><w:r><w:t>1</w:t></w:r></w:fldSimple>
            </w:hyperlink><w:bookmarkEnd w:id="9007199254740993"/><w:fldSimple w:instr=""><w:hyperlink/></w:fldSimple>`,
            ns,
        );
        expect(p.content).toStrictEqual([
            { type: 'bookmarkStart', id: '9007199254740993', name: 'Here' },
            {
                type: 'hyperlink',
                rId: 'rId7',
                anchor: 'Here',
                tooltip: '提示',
                tgtFrame: '_blank',
                docLocation: 'A',
                history: false,
                content: [
                    {
                        type: 'simpleField',
                        instr: ' PAGE ',
                        fldLock: false,
                        dirty: true,
                        content: [
                            {
                                type: 'run',
                                run: {
                                    rPr: undefined,
                                    content: [
                                        { type: 'text', text: '1', preserveSpace: undefined },
                                    ],
                                },
                            },
                        ],
                    },
                ],
            },
            { type: 'bookmarkEnd', id: '9007199254740993' },
            {
                type: 'simpleField',
                instr: '',
                fldLock: undefined,
                dirty: undefined,
                content: [
                    {
                        type: 'hyperlink',
                        rId: undefined,
                        anchor: undefined,
                        tooltip: undefined,
                        tgtFrame: undefined,
                        docLocation: undefined,
                        history: undefined,
                        content: [],
                    },
                ],
            },
        ]);
    });

    it('超链接和简单域共用 32 层上限', () => {
        const nested =
            '<w:hyperlink><w:fldSimple w:instr="x">'.repeat(16) +
            '</w:fldSimple></w:hyperlink>'.repeat(16);
        expect(paragraph(nested).content).toHaveLength(1);
        expect(() => paragraph(`<w:hyperlink>${nested}</w:hyperlink>`)).toThrowError(error);
    });

    it.each([
        '<w:pPr/><w:pPr/>',
        '<w:r/><w:pPr/>',
        '<w:sdt/><w:pPr/>',
        '<w:t/>',
        '<w:hyperlink><w:pPr/></w:hyperlink>',
        '<w:bookmarkStart w:id="7"/>',
        '<w:bookmarkStart w:name="a"/>',
        '<w:bookmarkEnd/>',
        '<w:bookmarkEnd w:id="1.5"/>',
        '<w:fldSimple instr="PAGE"/>',
        '<w:fldSimple w:instr="x"><w:r/><w:fldData/></w:fldSimple>',
        '<w:hyperlink w:history="yes"/>',
    ])('拒绝非法段落内容 %s', (xml) => expect(() => paragraph(xml)).toThrowError(error));

    it.each([
        '<w:sectPr/><w:rPr/>',
        '<w:sectPr/><w:sectPr/>',
        '<w:sectPr/><w:jc w:val="start"/>',
        '<w:pStyle/>',
        '<w:keepNext/><w:keepNext/>',
        '<w:numPr><w:numId w:val="2"/><w:ilvl w:val="0"/></w:numPr>',
        '<w:numPr><w:numId/></w:numPr>',
        '<w:pBdr><w:top/></w:pBdr>',
        '<w:pBdr><w:left w:val="bad"/></w:pBdr>',
        '<w:pBdr><w:top w:val="single" w:sz="1pt"/></w:pBdr>',
        '<w:shd w:val="bad"/>',
        '<w:tabs/>',
        '<w:tabs><w:tab w:pos="12"/></w:tabs>',
        '<w:tabs><w:tab w:val="end"/></w:tabs>',
        '<w:spacing w:before="-1"/>',
        '<w:spacing w:lineRule="bad"/>',
        '<w:ind w:hanging="-3"/>',
        '<w:jc w:val="middle"/>',
        '<w:outlineLvl w:val="1.5"/>',
    ])('拒绝非法段落属性 %s', (xml) =>
        expect(() => paragraph(`<w:pPr>${xml}</w:pPr>`)).toThrowError(error),
    );

    it.each([
        '<w:pPr><w:keepNext w:val="on"/></w:pPr>',
        '<w:r><w:rPr><w:b w:val="off"/></w:rPr></w:r>',
        '<w:pPr><w:ind w:left="1"/></w:pPr>',
        '<w:pPr><w:jc w:val="right"/></w:pPr>',
        '<w:pPr><w:tabs><w:tab w:pos="0" w:val="left"/></w:tabs></w:pPr>',
        '<w:pPr><w:spacing w:beforeAutospacing="on"/></w:pPr>',
        '<w:hyperlink w:history="off"/>',
        '<w:fldSimple w:instr="x"><w:fldData/></w:fldSimple>',
        '<w:r><w:fldChar w:fldCharType="begin"><w:fldData/></w:fldChar></w:r>',
        '<w:r><w:pict/></w:r>',
    ])('仅 Transitional 接受 %s', (xml) => {
        expect(() => paragraph(xml)).not.toThrow();
        expect(() => paragraph(xml, strictWord)).toThrowError(error);
    });
});
