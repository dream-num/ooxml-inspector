import { openPackage } from '@ooxml-inspector/opc';
import { describe, expect, it } from 'vitest';
import { parseEndnotesPart, parseFootnotesPart } from '../../src/parts/notes/index.js';
import { parseSettingsPart } from '../../src/parts/settings/index.js';
import { readRun } from '../../src/parts/shared/run.js';
import { readSectionProperties } from '../../src/parts/shared/section-props.js';
import { makePackage, strictWord, word } from '../package.js';
import { hostError, readShared } from './shared.js';

function source(root: string, children: string, ns = word) {
    const path = `word/${root}.xml`;
    const xml = `<w:${root} xmlns:w="${ns}" xmlns:x="urn:other">${children}</w:${root}>`;
    const part = openPackage(makePackage({ path, xml })).part(path);
    if (!part) throw new Error('测试包缺少目标 Part');
    return part;
}

const settings = (xml: string, ns = word) => parseSettingsPart(source('settings', xml, ns));
const section = (xml: string, ns = word) => readShared('sectPr', xml, readSectionProperties, ns);
const settingsError = expect.objectContaining({
    code: 'INVALID_SETTINGS',
    path: '/word/settings.xml',
});

describe.each([
    ['footnote', 'INVALID_FOOTNOTES'],
    ['endnote', 'INVALID_ENDNOTES'],
] as const)('%s 的声明与引用', (item, code) => {
    const root = `${item}s` as const;
    const prop = `${item}Pr` as const;
    const other = item === 'footnote' ? 'endnote' : 'footnote';
    const wrap = (body: string) => `<w:${prop}>${body}</w:${prop}>`;
    const reference = (attrs: string) => `<w:${item}Reference ${attrs}/>`;
    function parse(body: string, ns = word) {
        const part = source(root, body, ns);
        return item === 'footnote'
            ? parseFootnotesPart(part).footnotes
            : parseEndnotesPart(part).endnotes;
    }

    it.each([word, strictWord])('保留空列表、空注项、显式普通项、重复编号与符号 %s', (ns) => {
        expect(parse('', ns)).toEqual([]);
        expect(
            parse(
                `<w:${item} w:id="+001"/><w:${item} w:id="+001" w:type="normal"/>
            <x:wrapper><w:${item}/></x:wrapper><w:${item} w:id=" -99999999999999999999 "/>`,
                ns,
            ),
        ).toStrictEqual([
            { id: '+001', blocks: [] },
            { id: '+001', type: 'normal', blocks: [] },
            { id: '-99999999999999999999', blocks: [] },
        ]);
    });

    it.each([
        `<w:${other} w:id="1"/>`,
        `<w:${item}/>`,
        `<w:${item} id="1"/>`,
        `<w:${item} w:id="2.5"/>`,
        `<w:${item} w:id="-1" w:type="bogus"/>`,
        ...['r', 'sectPr', 'tcPr'].map((child) => `<w:${item} w:id="0"><w:${child}/></w:${item}>`),
    ])('拒绝非法注项 %s', (xml) => {
        expect(() => parse(xml)).toThrowError(
            expect.objectContaining({ name: 'DocxError', code, path: `/word/${root}.xml` }),
        );
    });

    it.each([word, strictWord])('区分引用开关省略、显式真与假 %s', (ns) => {
        const values =
            ns === word ? ['true', 'false', '1', '0', 'on', 'off'] : ['true', 'false', '1', '0'];
        const xml =
            reference('w:id="+00"') +
            values.map((v) => reference(`w:id="-01" w:customMarkFollows="${v}"`)).join('');
        expect(readShared('r', xml, readRun, ns).content).toStrictEqual([
            { type: `${item}Reference`, id: '+00' },
            ...values.map((_, i) => ({
                type: `${item}Reference`,
                id: '-01',
                customMarkFollows: i % 2 === 0,
            })),
        ]);
    });
    it.each(['on', 'off'])('Strict 引用拒绝开关 %s', (value) => {
        const xml = reference(`w:id="1" w:customMarkFollows="${value}"`);
        expect(() => readShared('r', xml, readRun, strictWord)).toThrowError(hostError);
    });
    it.each([
        reference(''),
        reference('id="1"'),
        reference('w:id="x"'),
        reference('w:id="1" w:customMarkFollows="yes"'),
        `<w:${item}Reference w:id="1">*</w:${item}Reference>`,
        `<w:${item}Ref w:id="1"/>`,
        `<w:${item}Ref><w:t/></w:${item}Ref>`,
    ])('拒绝非法引用或编号标记 %s', (xml) => {
        expect(() => readShared('r', xml, readRun)).toThrowError(hostError);
    });

    it.each([word, strictWord])('设置允许零到三条特殊项引用，节属性不接受引用 %s', (ns) => {
        expect(settings('', ns)[prop]).toBeUndefined();
        expect(section('', ns)[prop]).toBeUndefined();
        expect(settings(wrap(''), ns)[prop]).toStrictEqual({});
        expect(section(wrap(''), ns)[prop]).toStrictEqual({});
        const ids = ['-1', '+00', '+00', '3'];
        for (const count of [1, 2, 3, 4]) {
            const list = ids.slice(0, count);
            const xml = wrap(list.map((id) => `<w:${item} w:id="${id}"/>`).join(''));
            if (count <= 3) expect(settings(xml, ns)[prop]).toStrictEqual({ [root]: list });
            else expect(() => settings(xml, ns)).toThrowError(settingsError);
            expect(() => section(xml, ns)).toThrowError(hostError);
        }
    });

    it.each([
        `<w:${item}/>`,
        `<w:${item} w:id="x"/>`,
        `<w:${item} w:id="1" w:type="separator"/>`,
        `<w:${item} w:id="1"><w:p/></w:${item}>`,
        `<w:${other} w:id="1"/>`,
        `<w:${item} w:id="1"/><w:numStart w:val="1"/>`,
    ])('拒绝设置中特殊项的非法声明 %s', (xml) => {
        expect(() => settings(wrap(xml))).toThrowError(settingsError);
    });

    it.each([
        '<w:pos/>',
        '<w:numFmt/>',
        '<w:numStart/>',
        '<w:numRestart/>',
        '<w:pos w:val="endSect"/>',
        '<w:numFmt w:val="unknown"/>',
        '<w:numStart w:val="1.5"/>',
        '<w:numRestart w:val="eachSection"/>',
        '<w:numStart w:val="0"/><w:numFmt w:val="decimal"/>',
        '<w:pos w:val="docEnd"/><w:pos w:val="docEnd"/>',
        '<w:numFmt w:val="custom"><w:t/></w:numFmt>',
    ])('按宿主拒绝非法属性或顺序 %s', (xml) => {
        expect(() => settings(wrap(xml))).toThrowError(settingsError);
        expect(() => section(wrap(xml))).toThrowError(hostError);
    });
});

describe('文档与节的脚注尾注属性', () => {
    it.each([word, strictWord])('保留自定义格式、空串与任意精度的起值 %s', (ns) => {
        const xml = `<w:footnotePr><w:pos w:val="docEnd"/><w:numFmt w:val="custom" w:format="001"/>
            <w:numStart w:val="9007199254740993"/><w:numRestart w:val="continuous"/></w:footnotePr>
            <w:endnotePr><w:pos w:val="docEnd"/><w:numFmt w:val="lowerRoman" w:format=""/>
            <w:numStart w:val="-4"/><w:numRestart w:val="eachPage"/></w:endnotePr>`;
        for (const props of [section(xml, ns), settings(xml, ns)]) {
            expect(props.footnotePr).toStrictEqual({
                pos: 'docEnd',
                numFmt: 'custom',
                format: '001',
                numStart: '9007199254740993',
                numRestart: 'continuous',
            });
            expect(props.endnotePr).toStrictEqual({
                pos: 'docEnd',
                numFmt: 'lowerRoman',
                format: '',
                numStart: -4,
                numRestart: 'eachPage',
            });
        }
    });
    it.each(['pageBottom', 'beneathText'])('仅脚注允许位置 %s', (pos) => {
        const val = `<w:pos w:val="${pos}"/>`;
        expect(section(`<w:footnotePr>${val}</w:footnotePr>`).footnotePr?.pos).toBe(pos);
        expect(() => settings(`<w:endnotePr>${val}</w:endnotePr>`)).toThrowError(settingsError);
    });
    it.each([
        '<w:compat/><w:footnotePr/>',
        '<w:endnotePr/><w:footnotePr/>',
        '<w:endnotePr/><w:endnotePr/>',
    ])('拒绝设置中的乱序与重复 %s', (xml) => {
        expect(() => settings(xml)).toThrowError(settingsError);
    });
    it('未建模的 updateFields 与 hdrShapeDefaults 仍整体跳过，不收紧既有设置路径', () => {
        expect(settings('<w:compat/><w:updateFields w:val="true"/>').compat).toStrictEqual({
            compatSettings: [],
        });
        expect(
            settings('<w:updateFields/><w:hdrShapeDefaults/><w:footnotePr/><w:compat/>').footnotePr,
        ).toStrictEqual({});
        expect(settings('<w:hdrShapeDefaults/><w:compat/>', strictWord).compat).toStrictEqual({
            compatSettings: [],
        });
    });
});
