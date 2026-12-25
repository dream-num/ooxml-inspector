import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { PptxError, openPresentation } from '../../../src/index.js';
import {
    parseCustomPropertiesPart,
    parseExtendedPropertiesPart,
} from '../../../src/parts/doc-props/index.js';
import { rel, rels } from '../facade/slide-deck.js';
import { contentTypes, part, snapshot, xml } from '../layout-master.js';

const transitional = 'http://schemas.openxmlformats.org/officeDocument/2006';
const strict = 'http://purl.oclc.org/ooxml/officeDocument';
const fmtid = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';
const app = {
    method: 'extendedProperties',
    kind: 'extended-properties',
    code: 'INVALID_EXTENDED_PROPERTIES',
    parse: parseExtendedPropertiesPart,
} as const;
const custom = {
    method: 'customProperties',
    kind: 'custom-properties',
    code: 'INVALID_CUSTOM_PROPERTIES',
    parse: parseCustomPropertiesPart,
} as const;

function properties(model: typeof app | typeof custom, body: string, isStrict = false) {
    const ns = isStrict ? strict : transitional;
    return `<Properties xmlns="${ns}/${isStrict ? model.method : model.kind}" xmlns:vt="${ns}/docPropsVTypes">${body}</Properties>`;
}

function property(value: string, pid = 2, extra = '') {
    return `<property fmtid="${fmtid}" pid="${pid}" ${extra}>${value}</property>`;
}

describe('扩展文档属性', () => {
    it.each([false, true])('保留统计、空字符串、向量和签名，Strict=%s', (isStrict) => {
        const raw = part(
            properties(
                app,
                `
            <Company/><Slides>2</Slides><HiddenSlides>1</HiddenSlides><Notes>0</Notes>
            <MMClips>3</MMClips><TotalTime>+7</TotalTime><Words>20</Words><Paragraphs>4</Paragraphs>
            <PresentationFormat>宽屏</PresentationFormat><Application>PowerPoint</Application>
            <AppVersion>16.0000</AppVersion><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>
            <LinksUpToDate>0</LinksUpToDate><SharedDoc>1</SharedDoc><HyperlinksChanged>true</HyperlinksChanged>
            <HeadingPairs><vt:vector size="2" baseType="variant">
                <vt:variant><vt:lpstr>幻灯片标题</vt:lpstr></vt:variant>
                <vt:variant><vt:i4>2</vt:i4></vt:variant>
            </vt:vector></HeadingPairs>
            <TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>A</vt:lpstr><vt:lpstr>B</vt:lpstr></vt:vector></TitlesOfParts>
            <HLinks><vt:vector size="1" baseType="variant"><vt:variant><vt:lpwstr>link</vt:lpwstr></vt:variant></vt:vector></HLinks>
            <DigSig><vt:blob>AQ ID</vt:blob></DigSig>`,
                isStrict,
            ),
        );
        const model = snapshot(() => parseExtendedPropertiesPart(raw), 'Properties');
        expect(model.rawPart).toBe(raw);
        expect(model).toMatchObject({
            Company: '',
            Template: undefined,
            Manager: undefined,
            Pages: undefined,
            Slides: 2,
            HiddenSlides: 1,
            Notes: 0,
            MMClips: 3,
            TotalTime: 7,
            Words: 20,
            Paragraphs: 4,
            PresentationFormat: '宽屏',
            Application: 'PowerPoint',
            AppVersion: '16.0000',
            DocSecurity: 0,
            ScaleCrop: false,
            LinksUpToDate: false,
            SharedDoc: true,
            HyperlinksChanged: true,
            HeadingPairs: {
                type: 'vector',
                baseType: 'variant',
                size: 2,
                items: [
                    { type: 'variant', value: { type: 'lpstr', value: '幻灯片标题' } },
                    { type: 'variant', value: { type: 'i4', value: 2 } },
                ],
            },
            TitlesOfParts: {
                baseType: 'lpstr',
                size: 2,
                items: [
                    { type: 'lpstr', value: 'A' },
                    { type: 'lpstr', value: 'B' },
                ],
            },
            HLinks: {
                baseType: 'variant',
                size: 1,
                items: [{ type: 'variant', value: { type: 'lpwstr', value: 'link' } }],
            },
            DigSig: 'AQID',
        });
        expect(parseExtendedPropertiesPart(part(properties(app, ''))).Company).toBeUndefined();
    });

    it.each([
        '<Company/><Company/>',
        '<Slides>0</Slides><Slides>1</Slides>',
        '<Unknown/>',
        '<Company><bogus/></Company>',
        '<Company xmlns="urn:other"/>',
        '<Slides/>',
        '<Pages>abc</Pages>',
        '<Notes>2147483648</Notes>',
        '<ScaleCrop>yes</ScaleCrop>',
        '<HeadingPairs/>',
        '<HLinks><vt:vector baseType="lpstr" size="1"><vt:lpstr>A</vt:lpstr></vt:vector></HLinks>',
        '<TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>A</vt:lpstr></vt:vector></TitlesOfParts>',
        '<TitlesOfParts><vt:vector size="1" baseType="variant"><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></TitlesOfParts>',
        '<DigSig><vt:blob>!!!</vt:blob></DigSig>',
        '<DigSig><vt:i4>1</vt:i4></DigSig>',
        '<DigSig><vt:blob/><vt:blob/></DigSig>',
    ])('拒绝非法声明 %s', (body) => {
        expect(() => app.parse(part(properties(app, body)))).toThrow(
            expect.objectContaining({ name: 'PptxError', code: app.code, path: '/test.xml' }),
        );
    });
});

describe('自定义文档属性', () => {
    it.each([false, true])('保留属性顺序、类型与精度，Strict=%s', (isStrict) => {
        const entries = [
            ['lpwstr', 'Engineering'],
            ['i4', 42],
            ['r8', 98.5],
            ['bool', true],
            ['filetime', '2026-06-15T12:00:00Z'],
            ['i1', -128],
            ['i2', -32768],
            ['int', -42],
            ['ui1', 255],
            ['ui2', 65535],
            ['ui4', 4294967295],
            ['uint', 0],
            ['i8', '9007199254740993'],
            ['ui8', '18446744073709551615'],
            ['decimal', '12345678901234567890.1234'],
            ['cy', '12.3400'],
            ['error', '0x80004005'],
            ['clsid', fmtid],
            ['date', '2000-02-29T00:00:00+08:00'],
            ['bstr', ''],
            ['lpstr', ' A '],
            ['blob', 'AQID'],
            ['oblob', 'AQID'],
            ['stream', 'AQID'],
            ['ostream', 'AQID'],
            ['storage', 'AQID'],
            ['ostorage', 'AQID'],
        ] as const;
        const body =
            entries
                .map(([type, value], i) =>
                    property(
                        `<vt:${type}>${value}</vt:${type}>`,
                        i + 2,
                        i === 0 ? 'name="Department" linkTarget="A"' : '',
                    ),
                )
                .join('') +
            [
                '<vt:r4>16777217</vt:r4>',
                `<vt:vstream version="${fmtid}">AQID</vt:vstream>`,
                '<vt:empty/>',
                '<vt:null/>',
                '<vt:array baseType="i4" lBounds="-1" uBounds="0"><vt:i4>10</vt:i4><vt:i4>20</vt:i4></vt:array>',
                '<vt:vector baseType="variant" size="1"><vt:variant><vt:bstr>ok</vt:bstr></vt:variant></vt:vector>',
            ]
                .map((value, i) => property(value, 100 + i))
                .join('');
        const model = snapshot(
            () => custom.parse(part(properties(custom, body, isStrict))),
            'Properties',
        );
        expect(model.properties[0]).toEqual({
            fmtid,
            pid: 2,
            name: 'Department',
            linkTarget: 'A',
            value: { type: 'lpwstr', value: 'Engineering' },
        });
        expect(model.properties[1]).toMatchObject({ name: undefined, linkTarget: undefined });
        expect(model.properties.map((p) => p.value)).toEqual([
            ...entries.map(([type, value]) => ({ type, value })),
            { type: 'r4', value: 16777216 },
            { type: 'vstream', version: fmtid, value: 'AQID' },
            { type: 'empty' },
            { type: 'null' },
            {
                type: 'array',
                baseType: 'i4',
                lBounds: -1,
                uBounds: 0,
                items: [
                    { type: 'i4', value: 10 },
                    { type: 'i4', value: 20 },
                ],
            },
            {
                type: 'vector',
                baseType: 'variant',
                size: 1,
                items: [{ type: 'variant', value: { type: 'bstr', value: 'ok' } }],
            },
        ]);
    });

    it('允许空列表和不同 fmtid 下的相同 pid', () => {
        expect(
            custom.parse(part(`<Properties xmlns="${transitional}/custom-properties"/>`))
                .properties,
        ).toEqual([]);
        const entry = property('<vt:null/>');
        expect(
            custom.parse(part(properties(custom, entry + entry.replace('D5CD', 'A5CD'))))
                .properties,
        ).toHaveLength(2);
    });

    it.each([
        '<other/>',
        '<property pid="2"><vt:null/></property>',
        `<property fmtid="${fmtid}"><vt:null/></property>`,
        '<property fmtid="bad" pid="2"><vt:null/></property>',
        property('<vt:null/>', 1),
        property('<vt:null/>') + property('<vt:empty/>'),
        property(''),
        property('<vt:i4>1</vt:i4><vt:empty/>'),
        property('<vt:variant><vt:null/></vt:variant>'),
        property('<vt:null/>', 2, 'unknown="1"'),
        property('<vt:bool other="1">1</vt:bool>'),
        property('<vt:unknown/>'),
        property('<vt:i4>1<vt:null/></vt:i4>'),
        property('<vt:empty><vt:null/></vt:empty>'),
        property('<vt:empty>text</vt:empty>'),
        property('<vt:null>42</vt:null>'),
        property('<vt:filetime>2026-02-29T00:00:00Z</vt:filetime>'),
        property('<vt:i4>1\u00A0</vt:i4>'),
        property('<vt:r4>1e40</vt:r4>'),
        property('<vt:i8>9223372036854775808</vt:i8>'),
        property('<vt:array baseType="i4" lBounds="0" uBounds="1"><vt:i4>1</vt:i4></vt:array>'),
        property('<vt:vector size="1" baseType="variant"><vt:i4>1</vt:i4></vt:vector>'),
        property('<vt:vector size="1" baseType="int"><vt:int>1</vt:int></vt:vector>'),
        property('<vt:array baseType="i8" lBounds="0" uBounds="0"><vt:i8>1</vt:i8></vt:array>'),
        property(
            `<vt:vector size="1" baseType="variant">${'<vt:variant>'.repeat(33)}<vt:null/>${'</vt:variant>'.repeat(33)}</vt:vector>`,
        ),
    ])('拒绝非法声明 %s', (body) => {
        expect(() => custom.parse(part(properties(custom, body)))).toThrow(
            expect.objectContaining({ name: 'PptxError', code: custom.code, path: '/test.xml' }),
        );
    });
});

function presentation(relationships: string, target?: string) {
    return openPresentation(
        zipSync({
            '[Content_Types].xml': contentTypes,
            '_rels/.rels': rels(rel('root', 'officeDocument', 'deck.xml') + relationships),
            'deck.xml': strToU8(xml('presentation', '<p:notesSz cx="1" cy="1"/>')),
            ...(target === undefined ? {} : { 'meta/data.xml': strToU8(target) }),
        }),
    );
}

describe.each([app, custom])('包根关系与错误边界 $method', (model) => {
    const link = rel('a', model.kind, 'meta/./data.xml');
    const strictLink = rel('b', model.method, 'meta/data.xml', false, OFFICE_REL_STRICT_NS);
    const empty = properties(model, '');

    it('拒绝错误根元素、未知属性和混用的变体命名空间', () => {
        const body = model === app ? '<DigSig><vt:blob/></DigSig>' : property('<vt:null/>');
        for (const source of [
            '<Properties/>',
            `<Other xmlns="${transitional}/${model.kind}"/>`,
            empty.replace('<Properties ', '<Properties other="1" '),
            properties(model, body, true).replace(
                `${strict}/docPropsVTypes`,
                `${transitional}/docPropsVTypes`,
            ),
        ]) {
            expect(() => model.parse(part(source))).toThrow(PptxError);
        }
    });

    it('忽略错误拼写与孤立目标，并缓存缺失关系', () => {
        const pres = presentation(
            rel('a', model.method, 'meta/data.xml') +
                rel('b', model.kind, 'meta/data.xml', false, OFFICE_REL_STRICT_NS),
            empty,
        );
        const lookup = vi.spyOn(pres.rawPackage, 'relationships');
        expect(pres.parts[model.method]()).toBeUndefined();
        expect(pres.parts[model.method]()).toBeUndefined();
        expect(lookup).toHaveBeenCalledTimes(1);
    });

    it.each([false, true])('按需加载实际目标并复用实例，Strict=%s', (isStrict) => {
        const pres = presentation(isStrict ? strictLink : link, properties(model, '', isStrict));
        const target = pres.rawPackage.part('/meta/data.xml');
        if (!target) expect.fail('缺少目标');
        const read = vi.spyOn(target, 'bytes');
        expect(pres.diagnostics()).toEqual([]);
        expect(read).not.toHaveBeenCalled();
        const result = pres.parts[model.method]();
        expect(result?.rawPart).toBe(target);
        expect(result?.path).toBe('/meta/data.xml');
        expect(pres.parts[model.method]()).toBe(result);
        expect(read).toHaveBeenCalledTimes(1);
    });

    it.each([
        [link + strictLink, '/_rels/.rels'],
        [rel('a', model.kind, 'https://example.com/', true), '/_rels/.rels'],
        [link, '/meta/data.xml'],
    ] as const)('关系异常报告路径并允许重试 %s', (links, path) => {
        const pres = presentation(links);
        const lookup = vi.spyOn(pres.rawPackage, 'relationships');
        for (let i = 0; i < 2; i++) {
            expect(pres.parts[model.method]).toThrow(
                expect.objectContaining({ name: 'PptxError', code: model.code, path }),
            );
        }
        expect(lookup).toHaveBeenCalledTimes(2);
    });

    it('原样透出 XML 错误，解析失败后重新读取目标', () => {
        const pres = presentation(link, empty);
        const target = pres.rawPackage.part('/meta/data.xml');
        if (!target) expect.fail('缺少目标');
        const read = vi
            .spyOn(target, 'bytes')
            .mockReturnValueOnce(strToU8(empty.replace('</Properties>', '')))
            .mockReturnValueOnce(strToU8('<wrong/>'));
        const load = pres.parts[model.method];
        expect(load).toThrow(XmlError);
        expect(load).toThrow(expect.objectContaining({ code: model.code, path: target.path }));
        const result = load();
        expect(result?.rawPart).toBe(target);
        expect(load()).toBe(result);
        expect(read).toHaveBeenCalledTimes(3);
    });

    it('允许 mc:Ignorable、可忽略命名空间属性与 xml:space，仍拒绝未知无命名空间属性', () => {
        const mcAttrs =
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:example:ignorable" mc:Ignorable="x" x:flag="1"';
        const body =
            model.method === 'extendedProperties'
                ? '<Company xml:space="preserve"> Acme </Company>'
                : '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Note" x:tag="v"><vt:lpwstr xml:space="preserve"> hi </vt:lpwstr></property>';
        const xml = `<Properties xmlns="${transitional}/${model.kind}" xmlns:vt="${transitional}/docPropsVTypes" ${mcAttrs}>${body}</Properties>`;
        const parsed = model.parse(part(xml));
        if ('Company' in parsed) {
            expect(parsed.Company).toBe(' Acme ');
        } else {
            expect(parsed.properties[0]?.value).toEqual({ type: 'lpwstr', value: ' hi ' });
        }

        const badXml = `<Properties xmlns="${transitional}/${model.kind}" unexpected="1"/>`;
        expect(() => model.parse(part(badXml))).toThrow(
            expect.objectContaining({ name: 'PptxError', code: model.code }),
        );
    });
});
