import { openPackage } from '@ooxml-inspector/opc';
import { describe, expect, it } from 'vitest';
import { parseStylesPart } from '../../src/parts/styles/index.js';
import { makePackage, strictWord, word } from '../package.js';

function parse(children: string, ns = word) {
    const path = 'word/styles.xml';
    const xml = `<w:styles xmlns:w="${ns}" xmlns:x="urn:extension">${children}</w:styles>`;
    const part = openPackage(makePackage({ path, xml })).part(path);
    if (!part) throw new Error('测试包缺少样式');
    return parseStylesPart(part);
}

const error = expect.objectContaining({
    name: 'DocxError',
    code: 'INVALID_STYLES',
    path: '/word/styles.xml',
});

describe('StylesPart', () => {
    it('逐层区分省略和显式空容器', () => {
        expect(parse('')).toMatchObject({
            docDefaults: undefined,
            latentStyles: undefined,
            styles: [],
        });
        const empty = parse('<w:docDefaults/><w:latentStyles/><w:style/>');
        expect(empty.docDefaults).toStrictEqual({ rPrDefault: undefined, pPrDefault: undefined });
        expect(empty.latentStyles).toMatchObject({
            count: undefined,
            defLockedState: undefined,
            lsdExceptions: [],
        });
        expect(empty.styles[0]).toMatchObject({
            type: undefined,
            styleId: undefined,
            default: undefined,
            customStyle: undefined,
            tblStylePr: [],
        });
        expect(
            parse('<w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults>').docDefaults,
        ).toStrictEqual({
            rPrDefault: { rPr: undefined },
            pPrDefault: { pPr: undefined },
        });
        expect(
            parse(
                '<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault><w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>',
            ).docDefaults,
        ).toMatchObject({
            rPrDefault: { rPr: { b: undefined } },
            pPrDefault: { pPr: { jc: undefined } },
        });
    });

    it.each([word, strictWord])('默认属性与潜在样式按原顺序保留 %s', (ns) => {
        const part = parse(
            `<w:docDefaults>
            <w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>
            <w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault>
        </w:docDefaults>
        <w:latentStyles w:count="376" w:defLockedState="0" w:defUIPriority="99" w:defSemiHidden="true" w:defUnhideWhenUsed="1" w:defQFormat="false">
            <w:lsdException w:name="Normal" w:locked="1" w:uiPriority="0" w:semiHidden="0" w:unhideWhenUsed="0" w:qFormat="1"/>
            <x:extra><w:lsdException/></x:extra><w:lsdException w:name="Title"/>
        </w:latentStyles>`,
            ns,
        );
        expect(part.docDefaults).toMatchObject({
            rPrDefault: { rPr: { sz: 22 } },
            pPrDefault: { pPr: { spacing: { after: 160 } } },
        });
        expect(part.latentStyles).toMatchObject({
            count: 376,
            defLockedState: false,
            defUIPriority: 99,
            defSemiHidden: true,
            defUnhideWhenUsed: true,
            defQFormat: false,
            lsdExceptions: [
                {
                    name: 'Normal',
                    locked: true,
                    uiPriority: 0,
                    semiHidden: false,
                    unhideWhenUsed: false,
                    qFormat: true,
                },
                { name: 'Title', locked: undefined, qFormat: undefined },
            ],
        });
    });

    it.each([word, strictWord])('保留四类样式、重复标识、多个默认样式和未解析引用 %s', (ns) => {
        const part = parse(
            `<w:style w:type="paragraph" w:styleId="P" w:default="1" w:customStyle="0">
            <w:name w:val="Alpha"/><w:aliases w:val="A,B"/><w:basedOn w:val="P"/><w:next w:val="Missing"/><w:link w:val="C"/>
            <w:autoRedefine/><w:hidden/><w:uiPriority w:val="9007199254740993"/><w:semiHidden w:val="0"/>
            <w:unhideWhenUsed/><w:qFormat/><w:locked w:val="false"/>
            <w:personal/><w:personalCompose/><w:personalReply/><w:rsid w:val="12345678"/>
            <w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/></w:rPr>
        </w:style>
        <w:style w:type="paragraph" w:styleId="P" w:default="1"><w:name w:val="Beta"/></w:style>
        <w:style w:type="character" w:styleId="C"><w:link w:val="P"/></w:style>
        <w:style w:type="table"/>
        <w:style w:type="numbering"><w:pPr><w:numPr><w:numId w:val="5"/></w:numPr></w:pPr></w:style>
        <x:styles><w:style/></x:styles><w:style type="bad" w:styleId=""/>`,
            ns,
        );
        expect(part.styles).toMatchObject([
            {
                type: 'paragraph',
                styleId: 'P',
                default: true,
                customStyle: false,
                name: 'Alpha',
                aliases: 'A,B',
                basedOn: 'P',
                next: 'Missing',
                link: 'C',
                uiPriority: '9007199254740993',
                semiHidden: false,
                unhideWhenUsed: true,
                qFormat: true,
                locked: false,
                pPr: { keepNext: true },
                rPr: { b: true },
            },
            { type: 'paragraph', styleId: 'P', default: true, name: 'Beta' },
            { type: 'character', styleId: 'C', link: 'P' },
            { type: 'table', styleId: undefined },
            { type: 'numbering', pPr: { numPr: { numId: 5 } } },
            { type: undefined, styleId: '' },
        ]);
        expect(part.diagnostics).toEqual([]);
        expect(part.xmlDocument().findFirst('rsid', ns)?.attr('val', ns)).toBe('12345678');
    });

    it('表格样式及条件区域共用五种属性读取器，保留重复区域', () => {
        const props = `<w:pPr><w:jc w:val="left"/></w:pPr><w:rPr><w:i w:val="off"/></w:rPr>
            <w:tblPr><w:tblW w:w="120"/></w:tblPr><w:trPr><w:tblHeader/></w:trPr>
            <w:tcPr><w:shd w:val="clear" w:fill="AaBbCc"/></w:tcPr>`;
        const style = parse(`<w:style w:type="table" w:customStyle="on">${props}
            <w:tblStylePr w:type="firstRow">${props}</w:tblStylePr>
            <w:tblStylePr w:type="band1Horz"/><w:tblStylePr w:type="firstRow"/>
        </w:style>`).styles[0];
        const expected = {
            pPr: { jc: 'left' },
            rPr: { i: false },
            tblPr: { tblW: { w: 120 } },
            trPr: { tblHeader: true },
            tcPr: { shd: { fill: 'AaBbCc' } },
        };
        expect(style).toMatchObject({
            customStyle: true,
            ...expected,
            tblStylePr: [
                { type: 'firstRow', ...expected },
                { type: 'band1Horz' },
                { type: 'firstRow', tcPr: undefined },
            ],
        });
    });

    it.each([
        '<w:style w:default="on"/>',
        '<w:latentStyles w:defQFormat="off"/>',
        '<w:style><w:pPr><w:jc w:val="left"/></w:pPr></w:style>',
    ])('Strict 拒绝 Transitional 词法 %s', (xml) => {
        expect(() => parse(xml, strictWord)).toThrowError(error);
    });

    it.each([
        '<w:unknown/>',
        '<w:docDefaults/><w:docDefaults/>',
        '<w:latentStyles/><w:docDefaults/>',
        '<w:latentStyles/><w:latentStyles/>',
        '<w:style/><w:latentStyles/>',
        '<w:docDefaults><w:pPrDefault/><w:rPrDefault/></w:docDefaults>',
        '<w:docDefaults><w:rPrDefault><w:rPr/><w:rPr/></w:rPrDefault></w:docDefaults>',
        '<w:docDefaults><w:pPrDefault><w:rPr/></w:pPrDefault></w:docDefaults>',
        '<w:latentStyles w:count="1.5"/>',
        '<w:latentStyles><w:lsdException name="X"/></w:latentStyles>',
        '<w:latentStyles><w:lsdException w:name="X" w:locked="bad"/></w:latentStyles>',
        '<w:style w:type="linked"/>',
        '<w:style w:customStyle=""/>',
    ])('拒绝非法根序列或属性 %s', (xml) => expect(() => parse(xml)).toThrowError(error));

    it.each([
        '<w:name/>',
        '<w:basedOn val="A"/>',
        '<w:uiPriority w:val="1.2"/>',
        '<w:qFormat/><w:qFormat/>',
        '<w:hidden/><w:next w:val="A"/>',
        '<w:rsid/><w:personal/>',
        '<w:rPr/><w:pPr/>',
        '<w:pPr><w:sectPr/></w:pPr>',
        '<w:tblPr><w:tblPrChange w:id="1"><w:tblPr/></w:tblPrChange></w:tblPr>',
        '<w:tblStylePr/>',
        '<w:tblStylePr w:type="firstColumn"/>',
        '<w:tblStylePr w:type="firstCol"/><w:tcPr/>',
        '<w:tblStylePr w:type="neCell"><w:trPr/><w:tblPr/></w:tblStylePr>',
        '<w:tblStylePr w:type="swCell"><w:tcPr/><w:tcPr/></w:tblStylePr>',
    ])('拒绝非法样式子元素 %s', (xml) =>
        expect(() => parse(`<w:style>${xml}</w:style>`)).toThrowError(error),
    );
});
