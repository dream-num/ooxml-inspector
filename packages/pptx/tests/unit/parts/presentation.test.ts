import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
} from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
    PRESENTATION_STRICT_NS,
} from '../../../src/common/namespace.js';
import { trimXmlWs } from '../../../src/common/xml-attr.js';
import { PptxError } from '../../../src/errors.js';
import { parsePresentationPart } from '../../../src/parts/presentation/index.js';

function makePresentationPart(xml: string, partPath = 'ppt/presentation.xml') {
    const zipBytes = zipSync({
        '[Content_Types].xml': strToU8(
            `<?xml version="1.0" encoding="UTF-8"?>` +
                `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
                `<Default Extension="xml" ContentType="application/xml"/>` +
                '</Types>',
        ),
        [partPath]: strToU8(xml),
    });
    const pkg = openPackage(zipBytes);
    const part = pkg.part(`/${partPath}`);
    if (part === undefined) {
        throw new Error(`Missing test part /${partPath}`);
    }
    return part;
}

describe('parsePresentationPart', () => {
    it('parses minimal presentation with 0 slides and omitted optional attributes', () => {
        const part = makePresentationPart(
            `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
        );
        const model = parsePresentationPart(part);

        expect(model.path).toBe('/ppt/presentation.xml');
        expect(model.rawPart).toBe(part);
        expect(model.sldMasterIds).toEqual([]);
        expect(model.notesMasterId).toBeUndefined();
        expect(model.handoutMasterId).toBeUndefined();
        expect(model.sldIds).toEqual([]);
        expect(model.custShowLst).toBeUndefined();
        expect(model.sldSz).toBeUndefined();
        expect(model.notesSz).toEqual({ cx: 6858000, cy: 9144000 });
        expect(model.smartTags).toBeUndefined();
        expect(model.kinsoku).toBeUndefined();
        expect(model.defaultTextStyle).toBeUndefined();
        expect(model.modifyVerifier).toBeUndefined();
        expect(model.serverZoom).toBeUndefined();
        expect(model.firstSlideNum).toBeUndefined();
        expect(model.showSpecialPlsOnTitleSld).toBeUndefined();
        expect(model.rtl).toBeUndefined();
        expect(model.removePersonalInfoOnSave).toBeUndefined();
        expect(model.compatMode).toBeUndefined();
        expect(model.strictFirstAndLastChars).toBeUndefined();
        expect(model.embedTrueTypeFonts).toBeUndefined();
        expect(model.saveSubsetFonts).toBeUndefined();
        expect(model.autoCompressPictures).toBeUndefined();
        expect(model.bookmarkIdSeed).toBeUndefined();
        expect(model.conformance).toBeUndefined();
        expect(model.extLst).toEqual([]);

        const doc1 = model.xmlDocument();
        const doc2 = model.xmlDocument();
        expect(doc1).toBe(doc2);
        expect(doc1.root.name).toBe('presentation');
    });

    function readStyle(children: string, strict = false) {
        const part = makePresentationPart(
            `<p:presentation xmlns:p="${strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}">
                <p:notesSz cx="6858000" cy="9144000"/>
                <p:defaultTextStyle>${children}</p:defaultTextStyle>
            </p:presentation>`,
        );
        return parsePresentationPart(part).defaultTextStyle;
    }

    it.each([true, false])('读取默认段落、九级文本样式与扩展，Strict=%s', (strict) => {
        const levels = Array.from({ length: 9 }, (_, i) => `<a:lvl${i + 1}pPr marL="${i}"/>`);
        const style = readStyle(
            `<a:defPPr algn="l"/>${levels.join('')}<a:extLst><a:ext uri="list"><p:x/></a:ext></a:extLst>`,
            strict,
        );
        expect(style).toMatchObject({
            defPPr: { algn: 'l' },
            ...Object.fromEntries(levels.map((_, i) => [`lvl${i + 1}pPr`, { marL: i }])),
            extLst: [{ uri: 'list', node: { name: 'ext' } }],
        });
    });

    it('保留空的默认文本样式', () => {
        expect(readStyle('')).toMatchObject({ defPPr: undefined, lvl1pPr: undefined, extLst: [] });
    });

    it('默认文本样式保留 DrawingML 错误原因并透出 XML 语法错误', () => {
        expect(() => readStyle('<a:lvl1pPr/><a:defPPr/>')).toThrow(
            expect.objectContaining({
                name: 'PptxError',
                code: 'INVALID_PRESENTATION',
                path: '/ppt/presentation.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
        expect(() => readStyle('<a:defPPr>')).toThrow(XmlError);
    });

    it('parses full Transitional presentation, preserves sldId document order, and retains unknown extensions', () => {
        const part = makePresentationPart(
            `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}" serverZoom="50000" firstSlideNum="3" showSpecialPlsOnTitleSld="0" rtl="true" removePersonalInfoOnSave="1" compatMode="false" strictFirstAndLastChars="0" embedTrueTypeFonts="1" saveSubsetFonts="true" autoCompressPictures="0" bookmarkIdSeed="42" conformance="transitional"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"><p:extLst><p:ext uri="{MASTER-EXT}"><x:v xmlns:x="urn:test">1</x:v></p:ext></p:extLst></p:sldMasterId><p:sldMasterId r:id="rId2"/></p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst><p:handoutMasterIdLst><p:handoutMasterId r:id="rId4"/></p:handoutMasterIdLst><p:sldIdLst><p:sldId id="257" r:id="rId6"/><p:sldId id="256" r:id="rId5"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:defPPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></p:defaultTextStyle><p:extLst><p:ext uri="{ROOT-EXT}"><p14:sectionLst xmlns:p14="urn:p14"/></p:ext></p:extLst></p:presentation>`,
        );
        const model = parsePresentationPart(part);

        expect(model.serverZoom).toBe(50000);
        expect(model.firstSlideNum).toBe(3);
        expect(model.showSpecialPlsOnTitleSld).toBe(false);
        expect(model.rtl).toBe(true);
        expect(model.removePersonalInfoOnSave).toBe(true);
        expect(model.compatMode).toBe(false);
        expect(model.strictFirstAndLastChars).toBe(false);
        expect(model.embedTrueTypeFonts).toBe(true);
        expect(model.saveSubsetFonts).toBe(true);
        expect(model.autoCompressPictures).toBe(false);
        expect(model.bookmarkIdSeed).toBe(42);
        expect(model.conformance).toBe('transitional');

        expect(model.sldMasterIds).toHaveLength(2);
        expect(model.sldMasterIds[0]).toMatchObject({ id: 2147483648, rId: 'rId1' });
        expect(model.sldMasterIds[0]?.extLst[0]?.uri).toBe('{MASTER-EXT}');
        expect(model.sldMasterIds[1]).toEqual({ id: undefined, rId: 'rId2', extLst: [] });
        expect(model.notesMasterId).toEqual({ rId: 'rId3', extLst: [] });
        expect(model.handoutMasterId).toEqual({ rId: 'rId4', extLst: [] });
        expect(model.sldIds).toEqual([
            { id: 257, rId: 'rId6', extLst: [] },
            { id: 256, rId: 'rId5', extLst: [] },
        ]);
        expect(model.sldSz).toEqual({ cx: 9144000, cy: 6858000, type: 'screen4x3' });
        expect(model.extLst).toHaveLength(1);
        const rootExt = model.extLst[0];
        if (rootExt?.type !== 'unknown') expect.fail('缺少根级未知扩展');
        expect(rootExt?.uri).toBe('{ROOT-EXT}');
        expect(rootExt?.node).toBeDefined();
        expect(rootExt?.node.name).toBe('ext');
        expect(rootExt?.node.namespace).toBe(PRESENTATION_NS);
        expect(rootExt?.node.attr('uri')).toBe('{ROOT-EXT}');
        expect(rootExt?.node.findFirst('sectionLst')?.namespace).toBe('urn:p14');
        expect(rootExt?.node.rawStr()).toContain('p14:sectionLst');
        expect(() => JSON.stringify(rootExt?.node)).not.toThrow();
        expect(model.xmlDocument().findFirst('defaultTextStyle')).toBeDefined();
    });

    it('trims XML 1.0 whitespace linearly without stripping non-XML whitespace', () => {
        const longInternalSpaces = `a${' '.repeat(50_000)}b`;
        expect(trimXmlWs(` \t\r\n${longInternalSpaces}\n\r\t `)).toBe(longInternalSpaces);
        expect(trimXmlWs('\u00a0\f\vtest\u00a0')).toBe('\u00a0\f\vtest\u00a0');

        const part = makePresentationPart(
            `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:notesSz cx="6858000" cy="9144000"/><p:extLst><p:ext uri="  {${' '.repeat(40_000)}}  "/></p:extLst></p:presentation>`,
        );
        const model = parsePresentationPart(part);
        expect(model.extLst[0]?.uri).toBe(`{${' '.repeat(40_000)}}`);
    });

    it('supports Strict OOXML namespaces and percentage syntax while rejecting bare integer percentage in Strict', () => {
        const strictOk = makePresentationPart(
            `<p:presentation xmlns:p="${PRESENTATION_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}" serverZoom="75.5%" conformance="strict"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
        );
        const model = parsePresentationPart(strictOk);
        expect(model.serverZoom).toBe(75500);
        expect(model.conformance).toBe('strict');
        expect(model.sldIds).toEqual([{ id: 256, rId: 'rId1', extLst: [] }]);

        const strictBadPct = makePresentationPart(
            `<p:presentation xmlns:p="${PRESENTATION_STRICT_NS}" serverZoom="50000"><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
        );
        expect(() => parsePresentationPart(strictBadPct)).toThrowError(PptxError);
    });

    it('rejects malformed or out-of-spec presentation declarations with INVALID_PRESENTATION', () => {
        const invalidCases: Array<[string, string]> = [
            ['wrong root element', `<p:sld xmlns:p="${PRESENTATION_NS}"/>`],
            ['missing required notesSz', `<p:presentation xmlns:p="${PRESENTATION_NS}"/>`],
            [
                'out-of-order children (notesSz before sldSz)',
                `<p:presentation xmlns:p="${PRESENTATION_NS}"><p:notesSz cx="1" cy="1"/><p:sldSz cx="914400" cy="914400"/></p:presentation>`,
            ],
            [
                'duplicate sldIdLst',
                `<p:presentation xmlns:p="${PRESENTATION_NS}"><p:sldIdLst/><p:sldIdLst/><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'sldId below 256',
                `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:sldIdLst><p:sldId id="255" r:id="rId1"/></p:sldIdLst><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'duplicate sldId',
                `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'sldMasterId below 2147483648',
                `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:sldMasterIdLst><p:sldMasterId id="100" r:id="rId1"/></p:sldMasterIdLst><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'duplicate notesMasterId',
                `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:notesMasterIdLst><p:notesMasterId r:id="rId1"/><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'sldSz below 914400',
                `<p:presentation xmlns:p="${PRESENTATION_NS}"><p:sldSz cx="914399" cy="914400"/><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'empty sldSz type',
                `<p:presentation xmlns:p="${PRESENTATION_NS}"><p:sldSz cx="914400" cy="914400" type="   "/><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'duplicate notesMasterIdLst',
                `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:notesMasterIdLst><p:notesMasterId r:id="rId1"/></p:notesMasterIdLst><p:sldIdLst/><p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'notesMasterIdLst after extLst',
                `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:notesSz cx="1" cy="1"/><p:extLst/><p:notesMasterIdLst><p:notesMasterId r:id="rId1"/></p:notesMasterIdLst></p:presentation>`,
            ],
            [
                'invalid bookmarkIdSeed 0',
                `<p:presentation xmlns:p="${PRESENTATION_NS}" bookmarkIdSeed="0"><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'invalid conformance',
                `<p:presentation xmlns:p="${PRESENTATION_NS}" conformance="legacy"><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ],
            [
                'missing ext uri',
                `<p:presentation xmlns:p="${PRESENTATION_NS}"><p:notesSz cx="1" cy="1"/><p:extLst><p:ext/></p:extLst></p:presentation>`,
            ],
        ];

        for (const [label, xml] of invalidCases) {
            const part = makePresentationPart(xml);
            try {
                parsePresentationPart(part);
                expect.fail(`Expected PptxError for: ${label}`);
            } catch (err) {
                expect(err, label).toBeInstanceOf(PptxError);
                expect((err as PptxError).code, label).toBe('INVALID_PRESENTATION');
            }
        }
    });

    it('accepts out-of-order <p:notesMasterIdLst> and non-standard <p:sldSz type> with PartDiagnostics', () => {
        const model = parsePresentationPart(
            makePresentationPart(
                `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst><p:sldSz cx="12192000" cy="6858000" type=" wide "/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
            ),
        );
        expect(model.notesMasterId).toEqual({ rId: 'rId3', extLst: [] });
        expect(model.sldSz).toEqual({ cx: 12192000, cy: 6858000, type: undefined });
        expect(model.diagnostics).toEqual([
            expect.objectContaining({
                code: 'OUT_OF_ORDER_ELEMENT',
                element: 'notesMasterIdLst',
                path: '/ppt/presentation.xml',
            }),
            expect.objectContaining({
                code: 'INVALID_VALUE',
                element: 'sldSz',
                attribute: 'type',
                path: '/ppt/presentation.xml',
                rawValue: ' wide ',
            }),
        ]);
    });
});

describe('自定义放映', () => {
    const show = (attrs = 'id="0" name="Reverse"', body = '<p:sldLst/>') =>
        `<p:custShow ${attrs}>${body}</p:custShow>`;
    function parse(body: string, strict = false) {
        return parsePresentationPart(
            makePresentationPart(
                `<p:presentation xmlns:p="${strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS}" xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}" xmlns:x="urn:other"><p:notesSz cx="1" cy="1"/><p:custShowLst>${body}</p:custShowLst></p:presentation>`,
            ),
        ).custShowLst;
    }
    it('保留显式空列表和空名称', () => {
        expect(parse('')).toStrictEqual([]);
        expect(parse(show(undefined, '<p:sldLst/><p:extLst/>'))?.[0]?.extLst).toStrictEqual([]);
        expect(parse(show('id="4294967295" name=""'))).toStrictEqual([
            { id: 4294967295, name: '', sldLst: [], extLst: undefined },
        ]);
    });
    it.each([false, true])(
        '按序保留重复引用，名称逐字比较，未知扩展保留 XML strict=%s',
        (strict) => {
            const data = parse(
                show(
                    undefined,
                    '<p:sldLst><p:sld r:id="b"/><x:sld/><p:sld r:id="a"/><p:sld r:id="b"/></p:sldLst><p:extLst><p:ext uri="urn:x"><x:data/></p:ext></p:extLst>',
                ) +
                    show('id="1" name="reverse"') +
                    show('id="2" name=" Reverse "'),
                strict,
            );
            expect(data?.map((item) => item.name)).toEqual(['Reverse', 'reverse', ' Reverse ']);
            expect(data?.[0]?.sldLst).toEqual([{ rId: 'b' }, { rId: 'a' }, { rId: 'b' }]);
            expect(data?.[0]?.extLst?.[0]?.node.children()[0]?.namespace).toBe('urn:other');
        },
    );
    it.each([
        '<p:sld/>',
        show('name="a"'),
        show('id="1"'),
        show('id="-1" name="x"'),
        show('id="4294967296" name="x"'),
        show() + show('id="00" name="other"'),
        show() + show('id="1" name="Reverse"'),
        ...[
            '',
            '<p:sldLst/><p:sldLst/>',
            '<p:extLst/><p:sldLst/>',
            '<p:sldLst/><p:extLst mod="1"/>',
            '<p:sldLst/><p:extLst/><p:extLst/>',
            '<p:sldLst><p:other/></p:sldLst>',
            '<p:sldLst><p:sld/></p:sldLst>',
            '<p:sldLst><p:sld r:id=" "/></p:sldLst>',
            `<p:sldLst><p:sld xmlns:r="${OFFICE_REL_STRICT_NS}" r:id="rId2"/></p:sldLst>`,
            '<p:sldLst><p:sld r:id="rId2"><p:other/></p:sld></p:sldLst>',
        ].map((body) => show(undefined, body)),
    ])('拒绝非法放映定义 %#', (body) => {
        expect(() => parse(body)).toThrow(
            expect.objectContaining({
                code: 'INVALID_PRESENTATION',
                path: '/ppt/presentation.xml',
            }),
        );
    });
});

function parseOptionalBlocks(body: string, strict = false) {
    return parsePresentationPart(
        makePresentationPart(
            `<p:presentation xmlns:p="${strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS}"
                xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}"
                xmlns:wrong="${strict ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS}"
                xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:other">
                <p:notesSz cx="1" cy="1"/>${body}
            </p:presentation>`,
        ),
    );
}

describe('智能标记、行首行尾禁则与修改验证', () => {
    const parse = parseOptionalBlocks;
    const invalid = expect.objectContaining({
        name: 'PptxError',
        code: 'INVALID_PRESENTATION',
        path: '/ppt/presentation.xml',
    });
    const smartTags = '<p:smartTags r:id=" &#x9;rId7&#xA; " mc:Ignorable="x"/>';
    const kinsoku = '<p:kinsoku lang="ja-JP" invalStChars="。、" invalEndChars="（「"/>';
    const verifier = '<p:modifyVerifier/>';

    it.each([false, true])(
        '仅按宿主命名空间读取关系，保留禁则与相邻区块顺序，Strict=%s',
        (strict) => {
            const model = parse(
                `${smartTags}<p:embeddedFontLst/><p:custDataLst/>${kinsoku}<p:defaultTextStyle/>${verifier}<p:extLst/>`,
                strict,
            );
            expect(model.smartTags).toStrictEqual({ rId: 'rId7' });
            expect(model.kinsoku).toStrictEqual({
                lang: 'ja-JP',
                invalStChars: '。、',
                invalEndChars: '（「',
            });
            expect(() => parse('<p:smartTags wrong:id="rId7"/>', strict)).toThrow(invalid);
        },
    );

    it('禁则保留空白、显式空串和省略的语言', () => {
        expect(parse('<p:kinsoku invalStChars=" 。 " invalEndChars=" "/>').kinsoku).toStrictEqual({
            lang: undefined,
            invalStChars: ' 。 ',
            invalEndChars: ' ',
        });
        expect(
            parse('<p:kinsoku lang="" invalStChars="" invalEndChars="" mc:Ignorable="x"/>').kinsoku,
        ).toStrictEqual({
            lang: '',
            invalStChars: '',
            invalEndChars: '',
        });
    });

    it.each([
        '<p:smartTags/>',
        '<p:smartTags r:id=" &#xD; "/>',
        '<p:smartTags r:id="rId1"><p:extLst/></p:smartTags>',
        '<p:kinsoku invalStChars=""/>',
        '<p:kinsoku invalEndChars=""/>',
        '<p:kinsoku invalStChars="" invalEndChars=""><p:other/></p:kinsoku>',
        '<p:modifyVerifier><p:other/></p:modifyVerifier>',
        smartTags + smartTags,
        kinsoku + kinsoku,
        verifier + verifier,
        `<p:embeddedFontLst/>${smartTags}`,
        `<p:defaultTextStyle/>${kinsoku}`,
        `<p:extLst/>${verifier}`,
    ])('拒绝缺失或空白关系、缺失禁则属性、嵌套、重复和错序声明 %#', (xml) => {
        expect(() => parse(xml)).toThrow(invalid);
    });

    const common =
        'algorithmName=" SHA-512 " hashValue=" Y&#x9;Q== " saltValue="Y&#xA;WI&#xD;=" spinValue=" +4294967295 "';
    const legacy = {
        cryptProviderType: 'rsaAES',
        cryptAlgorithmClass: 'hash',
        cryptAlgorithmType: 'typeAny',
        cryptAlgorithmSid: 14,
        spinCount: 0,
        saltData: 'YWJj',
        hashData: 'ZA==',
        cryptProvider: ' provider ',
        algIdExt: 42,
        algIdExtSource: '',
        cryptProviderTypeExt: 4294967295,
        cryptProviderTypeExtSource: 'source',
    };
    const legacyAttrs = Object.entries(legacy).map(([name, value]) => `${name}="${value}"`);
    const expected = {
        algorithmName: ' SHA-512 ',
        hashValue: 'YQ==',
        saltValue: 'YWI=',
        spinValue: 4294967295,
    };

    it('空修改验证声明保留全部省略属性', () => {
        const keys = Object.keys({ ...expected, ...legacy });
        expect(parse(verifier).modifyVerifier).toStrictEqual(
            Object.fromEntries(keys.map((name) => [name, undefined])),
        );
    });

    it('Strict 读取四项公共属性并忽略其他命名空间的属性', () => {
        expect(
            parse(`<p:modifyVerifier ${common} mc:Ignorable="x" x:spinCount="1"/>`, true)
                .modifyVerifier,
        ).toMatchObject({
            ...expected,
            spinCount: undefined,
        });
    });

    it('Transitional 同时保留全部十六项属性', () => {
        expect(
            parse(`<p:modifyVerifier ${common} ${legacyAttrs.join(' ')}/>`).modifyVerifier,
        ).toStrictEqual({
            ...expected,
            ...legacy,
        });
    });

    it.each(legacyAttrs)('Strict 拒绝 Transitional 专有属性 %s', (attr) => {
        expect(() => parse(`<p:modifyVerifier ${attr}/>`, true)).toThrow(invalid);
    });

    it('接受自定义枚举、空二进制和含 XML 空白的旧式属性', () => {
        expect(
            parse(
                '<p:modifyVerifier cryptProviderType="custom" cryptAlgorithmClass="custom" cryptAlgorithmType="custom" saltData=" " hashData="Y Q = ="/>',
            ).modifyVerifier,
        ).toMatchObject({
            cryptProviderType: 'custom',
            cryptAlgorithmClass: 'custom',
            cryptAlgorithmType: 'custom',
            saltData: '',
            hashData: 'YQ==',
        });
        expect(
            parse('<p:modifyVerifier cryptProviderType="rsaFull"/>').modifyVerifier
                ?.cryptProviderType,
        ).toBe('rsaFull');
    });

    it.each([
        'hashValue="abc"',
        'saltValue="AA!A"',
        'hashData="AB=="',
        'saltData="AAB="',
        'hashValue="YQ=&#xA0;="',
        'saltValue="AA=A"',
        'spinValue="-1"',
        'cryptAlgorithmSid="0.5"',
        'spinCount="4294967296"',
        'algIdExt="1e2"',
        'cryptProviderTypeExt=""',
        'cryptProviderType="invalid"',
        'cryptAlgorithmClass="invalid"',
        'cryptAlgorithmType="invalid"',
    ])('拒绝非法修改验证属性 %s', (attr) => {
        expect(() => parse(`<p:modifyVerifier ${attr}/>`)).toThrow(invalid);
    });
});

describe('嵌入字体声明', () => {
    const parse = parseOptionalBlocks;
    const font =
        '<p:font typeface="A" panose="020B0604020202020204" pitchFamily="34" charset="-1"/>';
    const entry = (content: string) => `<p:embeddedFont>${content}</p:embeddedFont>`;
    const list = (content: string) => `<p:embeddedFontLst>${content}</p:embeddedFontLst>`;
    it.each([false, true])('保留空列表、字体与可选字形 strict=%s', (strict) => {
        expect(parse('', strict).embeddedFontLst).toBeUndefined();
        expect(parse(list(''), strict).embeddedFontLst).toStrictEqual([]);
        const model = parse(
            list(entry(font) + entry(`${font}<p:bold r:id=""/><p:boldItalic r:id=" f "/>`)),
            strict,
        );
        expect(model.embedTrueTypeFonts).toBeUndefined();
        expect(model.embeddedFontLst).toMatchObject([
            {
                font: {
                    typeface: 'A',
                    panose: '020B0604020202020204',
                    pitchFamily: 34,
                    charset: -1,
                },
                regular: undefined,
                bold: undefined,
                italic: undefined,
                boldItalic: undefined,
            },
            {
                regular: undefined,
                bold: { rId: '' },
                italic: undefined,
                boldItalic: { rId: ' f ' },
            },
        ]);
    });
    it.each([
        '',
        font + font,
        `${font}<p:bold/>`,
        `${font}<p:bold wrong:id="b"/>`,
        `${font}<p:bold r:id="a"/><p:regular r:id="b"/>`,
        `${font}<p:bold r:id="a"/><p:bold r:id="b"/>`,
        `${font}<p:italic r:id="x"><p:font/></p:italic>`,
    ])('拒绝缺失、重复、错序或嵌套声明 %#', (body) => {
        expect(() => parse(list(entry(body)))).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PRESENTATION',
                path: '/ppt/presentation.xml',
            }),
        );
    });
    it.each([
        '<p:font/>',
        '<p:font typeface="A" panose="bad"/>',
        '<p:font typeface="A" charset="128"/>',
    ])('保留字体属性错误来源 %#', (bad) => {
        expect(() => parse(list(entry(bad)))).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PRESENTATION',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
});

it.each([false, true])('演示文稿自定义数据仅保留同版关系属性 strict=%s', (strict) => {
    const parse = (body: string) =>
        parsePresentationPart(
            makePresentationPart(
                `<p:presentation xmlns:p="${strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS}" xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}" xmlns:x="${strict ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS}"><p:notesSz cx="1" cy="1"/>${body}</p:presentation>`,
            ),
        );
    expect(parse('').custDataLst).toBeUndefined();
    expect(
        parse('<p:custDataLst><p:custData r:id=" f "/><p:tags r:id="tags"/></p:custDataLst>')
            .custDataLst,
    ).toStrictEqual({ custData: [{ rId: ' f ' }], tags: { rId: 'tags' } });
    expect(() => parse('<p:custDataLst><p:tags x:id="bad"/></p:custDataLst>')).toThrowError(
        expect.objectContaining({ code: 'INVALID_PRESENTATION' }),
    );
});

describe('相册设置', () => {
    function read(content: string, ns = PRESENTATION_NS) {
        return parsePresentationPart(
            makePresentationPart(
                `<p:presentation xmlns:p="${ns}"><p:notesSz cx="1" cy="1"/>${content}</p:presentation>`,
            ),
        ).photoAlbum;
    }
    it('省略、空声明与显式默认值各自保留', () => {
        expect(read('')).toBeUndefined();
        expect(read('<p:photoAlbum/>')).toStrictEqual({
            layout: undefined,
            frame: undefined,
            bw: undefined,
            showCaptions: undefined,
            extLst: undefined,
        });
        expect(
            read(
                '<p:photoAlbum layout="fitToSlide" frame="frameStyle1" bw="0" showCaptions="false"><p:extLst/></p:photoAlbum>',
            ),
        ).toStrictEqual({
            layout: 'fitToSlide',
            frame: 'frameStyle1',
            bw: false,
            showCaptions: false,
            extLst: [],
        });
    });
    it.each([PRESENTATION_NS, PRESENTATION_STRICT_NS])('读取布局、边框和扩展 %s', (ns) => {
        const album = read(
            '<p:photoAlbum layout=" 4pic " frame="frameStyle3" bw="true" showCaptions="1"><p:extLst><p:ext uri="album"><x:extra xmlns:x="urn:x"/></p:ext></p:extLst></p:photoAlbum>',
            ns,
        );
        expect(album).toMatchObject({
            layout: '4pic',
            frame: 'frameStyle3',
            bw: true,
            showCaptions: true,
            extLst: [{ uri: 'album', node: { name: 'ext' } }],
        });
    });
    it.each([
        '<p:photoAlbum layout="3pic"/>',
        '<p:photoAlbum frame="frameStyle8"/>',
        '<p:photoAlbum bw="yes"/>',
        '<p:photoAlbum showCaptions=""/>',
        '<p:photoAlbum><p:extLst mod="0"/></p:photoAlbum>',
        '<p:photoAlbum><p:extLst/><p:extLst/></p:photoAlbum>',
        '<p:photoAlbum><p:pic/></p:photoAlbum>',
        '<p:photoAlbum/><p:photoAlbum/>',
        '<p:custDataLst/><p:photoAlbum/>',
    ])('拒绝非法相册声明 %#', (xml) => {
        expect(() => read(xml)).toThrow(
            expect.objectContaining({
                code: 'INVALID_PRESENTATION',
                path: '/ppt/presentation.xml',
            }),
        );
    });
});
