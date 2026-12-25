import { openPackage } from '@ooxml-inspector/opc';
import { describe, expect, it } from 'vitest';
import { parseDocumentPart } from '../../src/parts/document/index.js';
import { documentXml, makePackage, strictWord, word } from '../package.js';

function parse(xml: string) {
    const part = openPackage(makePackage({ xml })).part('/word/document.xml');
    if (!part) throw new Error('测试包缺少主文档');
    return parseDocumentPart(part).document;
}

function invalid(xml: string) {
    expect(() => parse(xml)).toThrowError(
        expect.objectContaining({
            name: 'DocxError',
            code: 'INVALID_DOCUMENT',
            path: '/word/document.xml',
        }),
    );
}

describe('DocumentPart', () => {
    it.each([word, strictWord])('区分省略、空元素与显式声明 %s', (ns) => {
        const model = parse(documentXml('', '', ns));
        expect(model.body).toBeUndefined();
        expect(model.background).toBeUndefined();
        expect(model.conformance).toBeUndefined();
        const empty = parse(documentXml('<w:background/><w:body/>', '', ns));
        expect(empty.body).toStrictEqual({ blocks: [], sectPr: undefined });
        expect(empty.background).toStrictEqual({
            color: undefined,
            themeColor: undefined,
            themeTint: undefined,
            themeShade: undefined,
        });
        const full = parse(
            documentXml(
                '<w:background w:color="AbCd09" w:themeColor="followedHyperlink" w:themeTint="0b" w:themeShade="EF"><w:drawing><w:unknown/></w:drawing></w:background><w:body/>',
                'w:conformance="strict"',
                ns,
            ),
        );
        expect(full.conformance).toBe('strict');
        expect(full.background).toStrictEqual({
            color: 'AbCd09',
            themeColor: 'followedHyperlink',
            themeTint: '0b',
            themeShade: 'EF',
        });
    });

    it('按根命名空间匹配属性和子元素，跳过其他命名空间整棵子树', () => {
        const model =
            parse(`<document xmlns="${strictWord}" xmlns:a="${strictWord}" xmlns:w="${word}" xmlns:x="urn:ext"
            conformance="bad" w:conformance="bad" a:conformance="transitional">
            <x:extra><body/></x:extra><w:body/><background color="bad" w:themeTint="bad" a:color="auto"/>
            <body><w:r/><x:any><sectPr/></x:any><p/></body><x:body/>
        </document>`);
        expect(model.conformance).toBe('transitional');
        expect(model.background?.color).toBe('auto');
        expect(model.background?.themeTint).toBeUndefined();
        expect(model.body?.blocks).toHaveLength(1);
        const other = parse(
            documentXml(`<x:body xmlns:x="${strictWord}"/>`, 'conformance="strict"'),
        );
        expect(other.conformance).toBeUndefined();
        expect(other.body).toBeUndefined();
    });

    it('色调与明暗可独立出现，按第 2 级保留且不记诊断', () => {
        for (const attr of ['themeTint', 'themeShade'] as const) {
            const model = parse(
                documentXml(
                    `<w:background w:${attr}="00"><v:background xmlns:v="urn:schemas-microsoft-com:vml"><w:body/></v:background></w:background>`,
                ),
            );
            expect(model.background?.[attr]).toBe('00');
            expect(model.background?.themeColor).toBeUndefined();
            expect(model.diagnostics).toEqual([]);
            expect(model.body).toBeUndefined();
        }
    });

    it('允许交错块、范围标记、修订和末节，收集直属段落与表格', () => {
        const model = parse(
            documentXml(`<w:body xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
            <w:bookmarkStart/><w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:tbl><w:tblPr/></w:tbl><w:p/>
            <w:bookmarkEnd/><w:customXml/><w:sdt/><w:proofErr/><w:permStart/><w:permEnd/>
            <w:ins w:id="2"/><w:del w:id="3"/><w:moveFrom w:id="4"/><w:moveTo w:id="5"/><w:customXmlMoveToRangeEnd/>
            <w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/><m:oMath/><m:oMathPara/><w:altChunk/>
            <w:sectPr><w:pgSz/></w:sectPr></w:body>`),
        );
        expect(model.body?.blocks.map((block) => block.type)).toEqual([
            'paragraph',
            'table',
            'paragraph',
            'sdt',
            'ins',
            'del',
            'moveFrom',
            'moveTo',
            'commentRangeStart',
            'commentRangeEnd',
        ]);
        expect(model.xmlDocument().findFirst('pgSz', word)?.rawStr()).toBe('<w:pgSz/>');
    });

    it.each(['<document/>', '<document xmlns="urn:x"/>', `<w:body xmlns:w="${word}"/>`])(
        '拒绝错误的根 %s',
        invalid,
    );
    it.each(['', 'Strict', ' transitional ', 'loose'])('拒绝非法一致性类 %j', (value) => {
        invalid(documentXml('', `w:conformance="${value}"`));
    });
    it.each([
        'color="123"',
        'color="AUTO"',
        'themeColor="accent7"',
        'themeColor=" text1"',
        'themeTint="0"',
        'themeShade="gg"',
        'color=""',
    ])('拒绝非法背景属性 %s', (attr) => {
        invalid(documentXml(`<w:background w:${attr}/>`));
    });
    it.each([
        '<w:body/><w:background/>',
        '<w:body/><w:body/>',
        '<w:background/><w:background/>',
        '<w:p/>',
        '<w:unknown/>',
        '<w:background><w:p/></w:background>',
        '<w:background><w:drawing/><w:drawing/></w:background>',
        '<w:body><w:r/></w:body>',
        '<w:body><w:unknown/></w:body>',
        '<w:body><w:sectPr/><w:p/></w:body>',
        '<w:body><w:sectPr/><w:sectPr/></w:body>',
        '<w:body><w:sectPr/><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"/></w:body>',
    ])('拒绝非法结构 %s', (children) => invalid(documentXml(children)));
});
