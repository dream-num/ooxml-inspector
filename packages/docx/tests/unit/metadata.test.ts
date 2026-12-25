import { openPackage } from '@ooxml-inspector/opc';
import { describe, expect, it } from 'vitest';
import { parseCustomXmlPropertiesPart } from '../../src/parts/metadata/custom-xml.js';
import { parseFontTablePart } from '../../src/parts/metadata/font-table.js';
import {
    parseAppPropertiesPart,
    parseCustomPropertiesPart,
} from '../../src/parts/metadata/properties.js';
import { makePackage, office, strictWord, word } from '../package.js';

const guid = '{12345678-1234-4ABC-8DEF-1234567890AB}';
const base = 'http://schemas.openxmlformats.org/officeDocument/2006';
const vt = `xmlns:v="${base}/docPropsVTypes"`;
function source(xml: string) {
    const path = 'data.xml';
    const part = openPackage(makePackage({ path, xml })).part(path);
    if (!part) throw new Error('测试包缺少目标 Part');
    return part;
}
const error = (code: string) =>
    expect.objectContaining({ name: 'DocxError', code, path: '/data.xml' });

describe('字体表', () => {
    const fonts = (xml: string, ns = word) =>
        parseFontTablePart(
            source(
                `<w:fonts xmlns:w="${ns}" xmlns:r="${office.slice(0, -'/officeDocument'.length)}">${xml}</w:fonts>`,
            ),
        );
    it('读取所有字体字段、位图与四种嵌入引用，保留重复名称', () => {
        const embeds = ['embedRegular', 'embedBold', 'embedItalic', 'embedBoldItalic'] as const;
        const font = fonts(`<w:font w:name="ProbeFace">
            <w:altName w:val="A,,B"/><w:panose1 w:val="020B0604020202020204"/>
            <w:charset w:characterSet="GBK" w:val="00"/><w:family w:val="swiss"/><w:notTrueType/><w:pitch w:val="variable"/>
            <w:sig w:usb0="00000001" w:usb1="00000002" w:usb2="00000003" w:usb3="00000004" w:csb0="00000005" w:csb1="0000000f"/>
            ${embeds.map((name) => `<w:${name} r:id="${name}" w:fontKey="${guid}" w:subsetted="off"/>`).join('')}
        </w:font><w:font w:name="ProbeFace"/>`);
        expect(font.fonts).toMatchObject([
            {
                name: 'ProbeFace',
                altName: 'A,,B',
                panose1: '020B0604020202020204',
                charset: { val: '00', characterSet: 'GBK' },
                family: 'swiss',
                notTrueType: true,
                pitch: 'variable',
                sig: {
                    usb0: '00000001',
                    usb1: '00000002',
                    usb2: '00000003',
                    usb3: '00000004',
                    csb0: '00000005',
                    csb1: '0000000f',
                },
            },
            { name: 'ProbeFace' },
        ]);
        for (const name of embeds)
            expect(font.fonts[0]?.[name]).toEqual({ rId: name, fontKey: guid, subsetted: false });
        expect(fonts('').fonts).toEqual([]);
    });
    it.each([
        '<w:font name="X"/>',
        '<w:font/>',
        ...[
            '<w:panose1 w:val="00"/>',
            '<w:charset w:val="0"/>',
            '<w:sig w:usb0="00000000"/>',
            '<w:embedBold/>',
            '<w:embedItalic r:id="a" w:fontKey="bad"/>',
            '<w:pitch w:val="wide"/>',
            '<w:pitch w:val="fixed"/><w:family w:val="auto"/>',
        ].map((x) => `<w:font w:name="X">${x}</w:font>`),
    ])('拒绝非法声明 %s', (xml) =>
        expect(() => fonts(xml)).toThrowError(error('INVALID_FONT_TABLE')),
    );
    it('Strict 拒绝字符集短码和 Transitional 关系属性', () => {
        for (const xml of ['<w:charset w:val="00"/>', '<w:embedRegular r:id="x"/>'])
            expect(() => fonts(`<w:font w:name="X">${xml}</w:font>`, strictWord)).toThrowError(
                error('INVALID_FONT_TABLE'),
            );
    });
});

describe('数据项属性', () => {
    const props = (xml: string, id = `d:itemID="${guid}"`) =>
        parseCustomXmlPropertiesPart(
            source(`<d:datastoreItem xmlns:d="${base}/customXml" ${id}>${xml}</d:datastoreItem>`),
        );
    it('区分缺失、空集合和按序出现的命名空间', () => {
        expect(props('').schemaRefs).toBeUndefined();
        expect(props('<d:schemaRefs/>').schemaRefs).toEqual([]);
        expect(
            props(
                '<d:schemaRefs><d:schemaRef d:uri="urn:a"/><d:schemaRef d:uri=""/></d:schemaRefs>',
            ),
        ).toMatchObject({ itemId: guid, schemaRefs: ['urn:a', ''] });
    });
    it.each([
        ['', ''],
        ['', `itemID="${guid}"`],
        ['', `d:itemID="${guid.toLowerCase()}"`],
        ['<d:schemaRefs/><d:schemaRefs/>', undefined],
        ['<d:schemaRefs><d:schemaRef uri="a"/></d:schemaRefs>', undefined],
    ] as const)('拒绝缺失或非法的声明 %s %s', (xml, id) =>
        expect(() => props(xml, id)).toThrowError(error('INVALID_CUSTOM_XML')),
    );
});

describe('文档属性', () => {
    const app = (xml: string) =>
        parseAppPropertiesPart(
            source(`<Properties xmlns="${base}/extended-properties" ${vt}>${xml}</Properties>`),
        );
    const custom = (xml: string, strict = false) => {
        const ns = strict ? 'http://purl.oclc.org/ooxml/officeDocument' : base;
        const name = strict ? 'customProperties' : 'custom-properties';
        return parseCustomPropertiesPart(
            source(
                `<Properties xmlns="${ns}/${name}" xmlns:v="${ns}/docPropsVTypes">${xml}</Properties>`,
            ),
        );
    };
    const property = (value: string, attrs = `fmtid="${guid}" pid="-1"`) =>
        `<property ${attrs}>${value}</property>`;
    it('允许空根，按扩展属性类型读取标量和容器，不重算统计或向量长度', () => {
        expect(custom('').properties).toEqual([]);
        expect(app('').Pages).toBeUndefined();
        expect(
            app(`<DocSecurity>0</DocSecurity><Pages>-1</Pages><AppVersion>X</AppVersion><Template> A </Template>
            <ScaleCrop>0</ScaleCrop><SharedDoc>1</SharedDoc><DigSig><v:blob> YQ== </v:blob></DigSig>
            <TitlesOfParts><v:vector baseType="i4" size="2"><v:i4>1</v:i4></v:vector></TitlesOfParts>
            <HeadingPairs><v:vector baseType="variant" size="2"><v:variant><v:lpstr>标题</v:lpstr></v:variant><v:variant><v:i4>1</v:i4></v:variant></v:vector></HeadingPairs>`),
        ).toMatchObject({
            DocSecurity: 0,
            Pages: -1,
            AppVersion: 'X',
            Template: ' A ',
            ScaleCrop: false,
            SharedDoc: true,
            DigSig: 'YQ==',
            TitlesOfParts: {
                type: 'vector',
                baseType: 'i4',
                size: 2,
                items: [{ type: 'i4', value: 1 }],
            },
            HeadingPairs: {
                items: [
                    { type: 'variant', value: { type: 'lpstr', value: '标题' } },
                    { type: 'variant', value: { type: 'i4', value: 1 } },
                ],
            },
        });
    });
    it.each([
        '<Pages>1</Pages><Pages>2</Pages>',
        '<ScaleCrop>on</ScaleCrop>',
        '<Words>2147483648</Words>',
        '<Application><x/></Application>',
        '<HeadingPairs/>',
        '<TitlesOfParts><v:vector baseType="lpstr" size="1"/></TitlesOfParts>',
        '<DigSig><v:blob>///</v:blob></DigSig>',
    ])('拒绝扩展属性错误 %s', (xml) =>
        expect(() => app(xml)).toThrowError(error('INVALID_APP_PROPERTIES')),
    );
    describe.each([false, true])('浮点属性，Strict 为 %s', (strict) => {
        it.each(['r4', 'r8'])('%s 保留特殊值且拒绝非法拼写', (type) => {
            const read = (text: string) =>
                custom(property(`<v:${type}>${text}</v:${type}>`), strict).properties[0]?.value;
            expect(read('1.25')).toEqual({ type, value: 1.25 });
            for (const value of ['INF', '-INF', 'NaN']) {
                expect(read(value)).toEqual({ type, value });
                expect(read(` ${value} `)).toEqual({ type, value });
            }
            for (const text of ['+INF', 'inf', 'nan', 'Infinity'])
                expect(() => read(text)).toThrowError(error('INVALID_CUSTOM_PROPERTIES'));
        });
    });
    it('向量与 variant 沿每条路径最多嵌套 32 层，兄弟子树独立计数', () => {
        // 最外层向量占一层，其余层均为 variant。
        const nested = (depth: number) =>
            `${'<v:variant>'.repeat(depth - 1)}<v:i4>1</v:i4>${'</v:variant>'.repeat(depth - 1)}`;
        const read = (depth: number) =>
            custom(
                property(
                    `<v:vector baseType="variant" size="2">${nested(32)}${nested(depth)}</v:vector>`,
                ),
            ).properties[0]?.value;
        expect(read(32)).toMatchObject({
            type: 'vector',
            items: [{ type: 'variant' }, { type: 'variant' }],
        });
        expect(() => read(33)).toThrowError(error('INVALID_CUSTOM_PROPERTIES'));
    });
    it('保留负数和重复 pid、数组、流、日期与高精度数值', () => {
        const values = [
            '<v:i8>-9223372036854775808</v:i8>',
            '<v:ui8>18446744073709551615</v:ui8>',
            '<v:decimal>1.234567890123456789</v:decimal>',
            '<v:array baseType="bstr" lBounds="-1" uBounds="0"><v:bstr/><v:bstr>A</v:bstr></v:array>',
            `<v:vstream version="${guid}">AA==</v:vstream>`,
            '<v:filetime>2024-03-04T05:06:00Z</v:filetime>',
            '<v:r8>1.25</v:r8>',
            '<v:null/>',
        ];
        const list = custom(values.map((v) => property(v)).join('')).properties;
        expect(list[0]).toMatchObject({ fmtid: guid, pid: -1, name: undefined });
        expect(list.map((p) => p.value)).toEqual([
            { type: 'i8', value: '-9223372036854775808' },
            { type: 'ui8', value: '18446744073709551615' },
            { type: 'decimal', value: '1.234567890123456789' },
            {
                type: 'array',
                baseType: 'bstr',
                lBounds: -1,
                uBounds: 0,
                items: [
                    { type: 'bstr', value: '' },
                    { type: 'bstr', value: 'A' },
                ],
            },
            { type: 'vstream', version: guid, value: 'AA==' },
            { type: 'filetime', value: '2024-03-04T05:06:00Z' },
            { type: 'r8', value: 1.25 },
            { type: 'null' },
        ]);
    });
    it.each([
        property('<v:null/>', 'pid="1"'),
        property('<v:null/>', `fmtid="${guid}"`),
        ...[
            '',
            '<v:null/><v:empty/>',
            '<v:variant><v:i4>1</v:i4></v:variant>',
            '<v:i1>128</v:i1>',
            '<v:ui8>-1</v:ui8>',
            '<v:bool>on</v:bool>',
            '<v:date>bad</v:date>',
            '<v:vector size="1"><v:i4>1</v:i4></v:vector>',
            '<v:array baseType="int" lBounds="0"><v:int>1</v:int></v:array>',
            '<v:unknown/>',
            '<i4>1</i4>',
        ].map((v) => property(v)),
    ])('拒绝自定义属性错误 %s', (xml) =>
        expect(() => custom(xml)).toThrowError(error('INVALID_CUSTOM_PROPERTIES')),
    );
});
