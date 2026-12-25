import { openPackage } from '@ooxml-inspector/opc';
import { describe, expect, it } from 'vitest';
import { parseNumberingPart } from '../../src/parts/numbering/index.js';
import { makePackage, strictWord, word } from '../package.js';

function parse(children: string, ns = word) {
    const path = 'word/numbering.xml';
    const xml = `<w:numbering xmlns:w="${ns}" xmlns:x="urn:extension">${children}</w:numbering>`;
    const part = openPackage(makePackage({ path, xml })).part(path);
    if (!part) throw new Error('测试包缺少编号');
    return parseNumberingPart(part);
}

function definition(level: string) {
    return `<w:abstractNum w:abstractNumId="7">${level}</w:abstractNum>`;
}

function instance(overrides: string) {
    return `<w:num w:numId="5"><w:abstractNumId w:val="7"/>${overrides}</w:num>`;
}

const error = expect.objectContaining({
    name: 'DocxError',
    code: 'INVALID_NUMBERING',
    path: '/word/numbering.xml',
});

describe('NumberingPart', () => {
    it.each([word, strictWord])('按序读取图片标识、抽象定义、实例和覆盖 %s', (ns) => {
        const part = parse(
            `<w:numPicBullet w:numPicBulletId="3"><w:drawing><w:num/></w:drawing></w:numPicBullet>
            <x:extra><w:num/></x:extra>
            <w:abstractNum w:abstractNumId="0"/>
            <w:abstractNum w:abstractNumId="7">
                <w:nsid w:val="00ABcd09"/><w:multiLevelType w:val="singleLevel"/><w:tmpl w:val="0000000F"/>
                <w:name w:val="List"/><w:styleLink w:val="A"/><w:numStyleLink w:val="B"/>
                <w:lvl w:ilvl="0" w:tplc="00aBcD12" w:tentative="0">
                    <w:start w:val="3"/><w:numFmt w:val="custom" w:format="001"/><w:lvlRestart w:val="0"/>
                    <w:pStyle w:val="P"/><w:isLgl/><w:suff w:val="space"/><w:lvlText w:val="%1." w:null="1"/>
                    <w:lvlPicBulletId w:val="3"/><w:lvlJc w:val="start"/>
                    <w:pPr><w:ind w:start="440" w:hanging="440"/></w:pPr><w:rPr><w:b/></w:rPr>
                </w:lvl>
                <w:lvl w:ilvl="1"><w:lvlText/></w:lvl>
            </w:abstractNum>
            ${instance(`<w:lvlOverride w:ilvl="0"><w:startOverride w:val="9"/>
                <w:lvl w:ilvl="2"><w:numFmt w:val="upperRoman"/><w:lvlText w:val="" w:null="0"/></w:lvl>
            </w:lvlOverride><w:lvlOverride w:ilvl="0"/>`)}
            <w:num w:numId="9007199254740993"><w:abstractNumId w:val="8"/></w:num>
            <w:numIdMacAtCleanup w:val="0"/>`,
            ns,
        );
        expect(part.numPicBullets).toEqual([{ numPicBulletId: 3 }]);
        expect(part.abstractNums).toMatchObject([
            { abstractNumId: 0, levels: [] },
            {
                abstractNumId: 7,
                nsid: '00ABcd09',
                multiLevelType: 'singleLevel',
                tmpl: '0000000F',
                name: 'List',
                styleLink: 'A',
                numStyleLink: 'B',
                levels: [
                    {
                        ilvl: 0,
                        tplc: '00aBcD12',
                        tentative: false,
                        start: 3,
                        numFmt: 'custom',
                        format: '001',
                        lvlRestart: 0,
                        pStyle: 'P',
                        isLgl: true,
                        suff: 'space',
                        lvlText: { val: '%1.', isNull: true },
                        lvlPicBulletId: 3,
                        lvlJc: 'start',
                        pPr: { ind: { start: 440, hanging: 440 } },
                        rPr: { b: true },
                    },
                    {
                        ilvl: 1,
                        start: undefined,
                        tentative: undefined,
                        numFmt: undefined,
                        lvlText: { val: undefined, isNull: undefined },
                    },
                ],
            },
        ]);
        expect(part.instances).toMatchObject([
            {
                numId: 5,
                abstractNumId: 7,
                levelOverrides: [
                    {
                        ilvl: 0,
                        startOverride: 9,
                        lvl: {
                            ilvl: 2,
                            numFmt: 'upperRoman',
                            format: undefined,
                            lvlText: { val: '', isNull: false },
                        },
                    },
                    { ilvl: 0, startOverride: undefined, lvl: undefined },
                ],
            },
            { numId: '9007199254740993', abstractNumId: 8, levelOverrides: [] },
        ]);
        expect(part.numIdMacAtCleanup).toBe(0);
        expect(part.diagnostics).toEqual([]);
    });

    it('Transitional 整体跳过 VML 和 legacy 子树，保留物理方向', () => {
        const part =
            parse(`<w:numPicBullet w:numPicBulletId="1"><w:pict><x:shape/></w:pict></w:numPicBullet>
            ${definition(`<w:lvl w:ilvl="0" w:tentative="on"><w:numFmt w:val="bullet"/><w:lvlPicBulletId w:val="1"/>
                <w:legacy><w:lvlJc w:val="bad"/></w:legacy><w:lvlJc w:val="left"/></w:lvl>`)}`);
        expect(part.abstractNums[0]?.levels[0]).toMatchObject({
            tentative: true,
            numFmt: 'bullet',
            lvlJc: 'left',
        });
        expect(part.xmlDocument().findFirst('shape', 'urn:extension')?.rawStr()).toBe('<x:shape/>');
    });

    it('图片项目符号仅有兼容分支时保留标识，不展开分支', () => {
        const part = parse(`<w:numPicBullet w:numPicBulletId="0">
            <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
                <mc:Choice Requires="x"><w:drawing/></mc:Choice>
                <mc:Fallback><w:pict/></mc:Fallback>
            </mc:AlternateContent>
        </w:numPicBullet>`);
        expect(part.numPicBullets).toStrictEqual([{ numPicBulletId: 0 }]);
        expect(part.xmlDocument().findFirst('pict', word)?.rawStr()).toBe('<w:pict/>');
    });

    it('省略实例标识按第 3 级记录诊断，不猜测标识或修复引用', () => {
        const part = parse('<w:num><w:abstractNumId w:val="7"/></w:num>');
        expect(part.instances).toStrictEqual([
            { numId: undefined, abstractNumId: 7, levelOverrides: [] },
        ]);
        expect(part.diagnostics).toStrictEqual([
            {
                code: 'MISSING_REQUIRED_ATTRIBUTE',
                path: part.path,
                message: expect.any(String),
                element: 'num',
                attribute: 'numId',
            },
        ]);
    });

    it('级别和覆盖的数量上限与 ilvl 取值独立', () => {
        const levels = '<w:lvl w:ilvl="-1"/>'.repeat(9);
        const overrides = '<w:lvlOverride w:ilvl="12"/>'.repeat(9);
        const part = parse(definition(levels) + instance(overrides));
        expect(part.abstractNums[0]?.levels.map((l) => l.ilvl)).toEqual(Array(9).fill(-1));
        expect(part.instances[0]?.levelOverrides.map((l) => l.ilvl)).toEqual(Array(9).fill(12));
        expect(part.numIdMacAtCleanup).toBeUndefined();
        expect(() => parse(definition(`${levels}<w:lvl w:ilvl="1"/>`))).toThrowError(error);
        expect(() => parse(instance(`${overrides}<w:lvlOverride w:ilvl="1"/>`))).toThrowError(
            error,
        );
    });

    it.each([
        '<w:numPicBullet w:numPicBulletId="1"><w:pict/></w:numPicBullet>',
        definition('<w:lvl w:ilvl="0"><w:legacy/></w:lvl>'),
        definition('<w:lvl w:ilvl="0"><w:lvlJc w:val="right"/></w:lvl>'),
        definition('<w:lvl w:ilvl="0" w:tentative="off"/>'),
    ])('Strict 拒绝 Transitional 写法 %s', (xml) =>
        expect(() => parse(xml, strictWord)).toThrowError(error),
    );

    it.each([
        '<w:lvl/>',
        '<w:numPicBullet><w:drawing/></w:numPicBullet>',
        '<w:numPicBullet w:numPicBulletId="1"/>',
        '<w:numPicBullet w:numPicBulletId="1"><w:pict/><w:drawing/></w:numPicBullet>',
        `${definition('')}<w:numPicBullet w:numPicBulletId="0"><w:drawing/></w:numPicBullet>`,
        instance('') + definition(''),
        '<w:numIdMacAtCleanup/>',
        '<w:numIdMacAtCleanup w:val="0"/>'.repeat(2),
        `<w:numIdMacAtCleanup w:val="1"/>${instance('')}`,
        '<w:abstractNum/>',
        '<w:abstractNum w:abstractNumId="1.2"/>',
        definition('<w:nsid w:val="111"/>'),
        definition('<w:tmpl w:val="FFFFFFFF"/><w:nsid w:val="00000000"/>'),
        definition('<w:multiLevelType w:val="multiLevel"/>'),
        definition('<w:styleLink/>'),
        definition('<w:lvl/>'),
        definition('<w:lvl w:ilvl="0" w:tplc="0000000G"/>'),
        definition('<w:lvl w:ilvl="0"/><w:name w:val="late"/>'),
        '<w:num w:numId=""><w:abstractNumId w:val="0"/></w:num>',
        '<w:num w:numId="1"/>',
        '<w:num w:numId="bad"><w:abstractNumId w:val="0"/></w:num>',
        '<w:num><w:abstractNumId/></w:num>',
        '<w:num><w:lvlOverride w:ilvl="1"/><w:abstractNumId w:val="1"/></w:num>',
        instance('<w:abstractNumId w:val="0"/>'),
        instance('<w:lvlOverride/>'),
        instance('<w:lvlOverride w:ilvl="0"><w:startOverride/></w:lvlOverride>'),
        instance(
            '<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="1"/><w:startOverride w:val="1"/></w:lvlOverride>',
        ),
        instance('<w:lvlOverride w:ilvl="0"><w:lvl/></w:lvlOverride>'),
    ])('拒绝非法编号结构与属性 %s', (xml) => expect(() => parse(xml)).toThrowError(error));

    it('Strict 缺失 w:num/@w:numId 时直接拒绝', () => {
        expect(() => parse('<w:num><w:abstractNumId w:val="0"/></w:num>', strictWord)).toThrowError(
            error,
        );
    });

    it.each([
        '<w:start/>',
        '<w:start w:val="0"/>'.repeat(2),
        '<w:numFmt/>',
        '<w:numFmt w:val="unknown"/>',
        '<w:suff w:val="none"/>',
        '<w:lvlText w:null="yes"/>',
        '<w:lvlPicBulletId w:val="a"/>',
        '<w:lvlJc/>',
        '<w:lvlJc w:val="start"/><w:legacy/>',
        '<w:legacy/><w:lvlPicBulletId w:val="1"/>',
        '<w:pPr><w:rPr/></w:pPr>',
        '<w:rPr/><w:pPr/>',
    ])('拒绝非法级别 %s', (xml) =>
        expect(() => parse(definition(`<w:lvl w:ilvl="0">${xml}</w:lvl>`))).toThrowError(error),
    );
});
