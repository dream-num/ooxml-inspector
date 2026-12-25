import { openPackage } from '@ooxml-inspector/opc';
import { describe, expect, it } from 'vitest';
import { parseSettingsPart } from '../../src/parts/settings/index.js';
import { makePackage, strictWord, word } from '../package.js';

function parse(children: string, ns = word) {
    const path = 'word/settings.xml';
    const xml = `<w:settings xmlns:w="${ns}" xmlns:x="urn:other">${children}</w:settings>`;
    const part = openPackage(makePackage({ path, xml })).part(path);
    if (!part) throw new Error('测试包缺少文档设置');
    return parseSettingsPart(part);
}

const error = expect.objectContaining({
    name: 'DocxError',
    code: 'INVALID_SETTINGS',
    path: '/word/settings.xml',
});

describe('SettingsPart', () => {
    it.each([word, strictWord])('区分省略、空元素与显式值 %s', (ns) => {
        expect(parse('', ns)).toMatchObject({
            zoom: undefined,
            trackRevisions: undefined,
            documentProtection: undefined,
            defaultTabStop: undefined,
            evenAndOddHeaders: undefined,
            compat: undefined,
        });
        const part = parse(
            '<w:zoom/><w:trackRevisions/><w:documentProtection/><w:defaultTabStop w:val="0"/><w:evenAndOddHeaders/><w:compat/>',
            ns,
        );
        expect(part.zoom).toStrictEqual({ val: undefined, percent: undefined });
        expect(part.trackRevisions).toBe(true);
        expect(part.documentProtection).toMatchObject({
            edit: undefined,
            formatting: undefined,
            enforcement: undefined,
            hash: undefined,
        });
        expect(part.defaultTabStop).toBe(0);
        expect(part.evenAndOddHeaders).toBe(true);
        expect(part.compat).toStrictEqual({ compatSettings: [] });
        expect(part.diagnostics).toEqual([]);
    });

    it.each([word, strictWord])('保留百分比、带单位制表位和保护声明 %s', (ns) => {
        const part = parse(
            `<w:zoom w:val="bestFit" w:percent="082.50%"/>
            <w:trackRevisions w:val="false"/>
            <w:documentProtection w:edit="trackedChanges" w:formatting="1" w:enforcement="0"
                w:algorithmName="custom" w:hashValue="AQID" w:saltValue="BA==" w:spinCount="9007199254740993"/>
            <w:defaultTabStop w:val="12.70mm"/><w:evenAndOddHeaders w:val="0"/>`,
            ns,
        );
        expect(part.zoom).toStrictEqual({ val: 'bestFit', percent: '082.50%' });
        expect(part.trackRevisions).toBe(false);
        expect(part.documentProtection).toMatchObject({
            edit: 'trackedChanges',
            formatting: true,
            enforcement: false,
            algorithmName: 'custom',
            hashValue: 'AQID',
            saltValue: 'BA==',
            spinCount: '9007199254740993',
        });
        expect(part.defaultTabStop).toBe('12.70mm');
        expect(part.evenAndOddHeaders).toBe(false);
    });

    it('读取 Transitional 裸整数、开关与两组独立的保护参数', () => {
        const part = parse(`<w:zoom w:val="none" w:percent="100"/>
            <w:trackRevisions w:val="off"/>
            <w:documentProtection w:edit="readOnly" w:formatting="off" w:enforcement="on"
                w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny"
                w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:cryptProvider="provider"
                w:algIdExt="000000Ab" w:algIdExtSource="alg" w:cryptProviderTypeExt="000000Cd"
                w:cryptProviderTypeExtSource="type" w:hash="AQI=" w:salt="Aw==" w:spinCount="0"/>
            <w:defaultTabStop w:val="420"/><w:evenAndOddHeaders w:val="on"/>`);
        expect(part.zoom).toStrictEqual({ val: 'none', percent: 100 });
        expect(part.trackRevisions).toBe(false);
        expect(part.defaultTabStop).toBe(420);
        expect(part.evenAndOddHeaders).toBe(true);
        expect(part.documentProtection).toMatchObject({
            edit: 'readOnly',
            formatting: false,
            enforcement: true,
            cryptProviderType: 'rsaAES',
            cryptAlgorithmClass: 'hash',
            cryptAlgorithmType: 'typeAny',
            cryptAlgorithmSid: 14,
            cryptSpinCount: 100000,
            cryptProvider: 'provider',
            algIdExt: '000000Ab',
            algIdExtSource: 'alg',
            cryptProviderTypeExt: '000000Cd',
            cryptProviderTypeExtSource: 'type',
            hash: 'AQI=',
            salt: 'Aw==',
            spinCount: 0,
        });
    });

    it('只读取直属设置和兼容项，保留重复、空串和省略态', () => {
        const part = parse(`<w:view><w:zoom w:percent="bad"/></w:view>
            <x:trackRevisions/><w:zoom w:percent="82.5%"/>
            <w:compat><w:useFELayout/><x:compatSetting/>
            <w:unknown><w:compatSetting w:name="nested"/></w:unknown>
            <w:compatSetting w:name="compatibilityMode" w:uri="urn:test" w:val="12"/>
            <w:compatSetting w:name="compatibilityMode" w:val=""/>
            <w:compatSetting name="unqualified" x:val="1"/></w:compat>`);
        expect(part.zoom).toStrictEqual({ val: undefined, percent: '82.5%' });
        expect(part.trackRevisions).toBeUndefined();
        expect(part.compat?.compatSettings).toStrictEqual([
            { name: 'compatibilityMode', uri: 'urn:test', val: '12' },
            { name: 'compatibilityMode', uri: undefined, val: '' },
            { name: undefined, uri: undefined, val: undefined },
        ]);
        expect(
            part.xmlDocument().root.child('compat', word)?.child('useFELayout', word),
        ).toBeDefined();
    });

    it.each([
        '<w:zoom w:percent="100"/>',
        '<w:trackRevisions w:val="off"/>',
        '<w:evenAndOddHeaders w:val="on"/>',
        '<w:documentProtection w:cryptSpinCount="0"/>',
        '<w:documentProtection w:hash=""/>',
    ])('Strict 拒绝 Transitional 专属声明 %s', (xml) => {
        expect(() => parse(xml, strictWord)).toThrowError(error);
    });

    it.each([
        '<w:zoom w:val="fit" w:percent="100"/>',
        '<w:zoom w:percent=""/>',
        '<w:zoom w:percent="82.5"/>',
        '<w:zoom w:percent="10pt"/>',
        '<w:zoom w:percent=" 10%"/>',
        '<w:defaultTabStop/>',
        '<w:defaultTabStop w:val="-1"/>',
        '<w:trackRevisions w:val=""/>',
        '<w:evenAndOddHeaders w:val="yes"/>',
        '<w:documentProtection w:edit="locked"/>',
        '<w:documentProtection w:formatting="2"/>',
        '<w:documentProtection w:cryptProviderType="rsa"/>',
        '<w:documentProtection w:cryptAlgorithmClass="other"/>',
        '<w:documentProtection w:cryptAlgorithmType="any"/>',
        '<w:documentProtection w:cryptAlgorithmSid="1.5"/>',
        '<w:documentProtection w:cryptSpinCount="NaN"/>',
        '<w:documentProtection w:hash="!"/>',
        '<w:documentProtection w:saltValue="AB=="/>',
        '<w:compat/><w:compat/>',
        '<w:trackRevisions w:val="0"/><w:trackRevisions/>',
        '<w:defaultTabStop w:val="720"/><w:view/><w:documentProtection/>',
    ])('拒绝非法词法、重复或乱序 %s', (xml) => {
        expect(() => parse(xml)).toThrowError(error);
    });

    it('线性扫描大尺寸 Base64 属性，不触发正则栈溢出', () => {
        const largeValid = 'A'.repeat(1_000_000);
        const part = parse(`<w:documentProtection w:hashValue="${largeValid}"/>`);
        expect(part.documentProtection?.hashValue).toBe(largeValid);
        const largeInvalid = `${'A'.repeat(999_999)}!`;
        expect(() => parse(`<w:documentProtection w:hashValue="${largeInvalid}"/>`)).toThrowError(
            error,
        );
    });
});
