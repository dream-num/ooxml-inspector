import { strToU8, zipSync } from 'fflate';
import { describe, expect, expectTypeOf, it } from 'vitest';

import {
    OFFICE_REL_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
    X12AC_NS,
    X14,
} from '../../../src/common/namespace.js';
import {
    type DataValidation,
    FRange,
    type X14DataValidation,
    openWorkbook,
} from '../../../src/index.js';

const uid = '{11111111-2222-3333-4444-555555555555}';

function worksheet(content = '', namespace = SPREADSHEET_NS) {
    const rel = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const bytes = zipSync({
        '[Content_Types].xml':
            strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
        </Types>`),
        '_rels/.rels': strToU8(
            `<Relationships xmlns="${rel}"><Relationship Id="r1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        ),
        'xl/workbook.xml': strToU8(`<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
            <sheets><sheet name="Entry" sheetId="1" r:id="r1"/></sheets>
        </workbook>`),
        'xl/_rels/workbook.xml.rels': strToU8(
            `<Relationships xmlns="${rel}"><Relationship Id="r1" Type="${OFFICE_REL_NS}/worksheet" Target="sheet.xml"/></Relationships>`,
        ),
        'xl/sheet.xml': strToU8(`<worksheet xmlns="${namespace}" xmlns:x14="${X14}"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:alt="urn:unsupported"
            xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"
            xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
            xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac">
            <sheetData/>${content}</worksheet>`),
    });
    const ws = openWorkbook(bytes).worksheetAt(0);
    if (!ws) throw new Error('缺少工作表');
    return ws;
}

function extension(rules: string) {
    return `<ext uri="{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"><x14:dataValidations>${rules}</x14:dataValidations></ext>`;
}

describe('数据验证门面', () => {
    it('无规则时缓存空列表', () => {
        const ws = worksheet();
        expect(ws.dataValidations()).toEqual([]);
        expect(ws.dataValidations()).toBe(ws.dataValidations());
        expect(ws.cell('A1').dataValidations()).toEqual([]);
    });

    it('先标准后各 x14 扩展，保留同标识规则，重叠区域只命中本条一次', () => {
        const ws =
            worksheet(`<dataValidations><dataValidation sqref="B2:C3 B2" xr:uid="${uid}"/></dataValidations>
            <extLst>
                ${extension(`<x14:dataValidation xr:uid="${uid}"><xm:sqref>B2</xm:sqref></x14:dataValidation>`)}
                <ext uri="other"/>
                ${extension('<x14:dataValidation><xm:sqref>B2 B4</xm:sqref></x14:dataValidation>')}
            </extLst>`);
        const cell = ws.cell('B2');
        expect(cell.exists).toBe(false);
        const hits = cell.dataValidations();
        const rules = ws.dataValidations();
        expect(ws.dataValidations()).toBe(rules);
        expect(rules.map((r) => [r.source, r.sqref, r.uid])).toEqual([
            ['standard', 'B2:C3 B2', uid],
            ['x14', 'B2', uid],
            ['x14', 'B2 B4', undefined],
        ]);
        expect(hits).toHaveLength(3);
        for (const [i, rule] of rules.entries()) {
            expect(hits[i]).toBe(rule);
            expect(rule).toMatchObject({
                type: 'none',
                operator: 'between',
                errorStyle: 'stop',
                imeMode: 'noControl',
                allowBlank: false,
                showDropDown: false,
                showInputMessage: false,
                showErrorMessage: false,
            });
            expect(rule.partModel.type).toBeUndefined();
            expect(rule.partModel.showDropDown).toBeUndefined();
        }
        expect(ws.cell('B4').dataValidations()[0]).toBe(rules[2]);
        expect(ws.cell('B3').dataValidations()).toHaveLength(1);
        expect(ws.usedRange()).toBeUndefined();
        expect([...ws.iterCells()]).toEqual([]);
    });

    const attributes = `type="whole" operator="notBetween" errorStyle="warning" imeMode="on"
        allowBlank="1" showDropDown="1" showInputMessage="1" showErrorMessage="1"
        errorTitle="Bad" error="Retry" promptTitle="Input" prompt="Number" xr:uid="${uid}"`;
    const explicit = {
        type: 'whole',
        operator: 'notBetween',
        errorStyle: 'warning',
        imeMode: 'on',
        allowBlank: true,
        showDropDown: true,
        showInputMessage: true,
        showErrorMessage: true,
        errorTitle: 'Bad',
        error: 'Retry',
        promptTitle: 'Input',
        prompt: 'Number',
        uid,
        formula1: '1',
        formula2: '10',
        list: undefined,
    };

    it('标准规则保留显式属性、公式与多区域顺序', () => {
        const ws = worksheet(`<dataValidations><dataValidation ${attributes} sqref="D5  A1:B2">
            <formula1>1</formula1><formula2>10</formula2></dataValidation></dataValidations>`);
        const [rule] = ws.dataValidations();
        if (rule?.source !== 'standard') throw new Error('缺少标准规则');
        expectTypeOf(rule.partModel).toEqualTypeOf<DataValidation>();
        expect(rule.partModel).toBe(ws.parts.worksheet.dataValidations?.dataValidations[0]);
        expect(rule).toMatchObject({ ...explicit, sqref: 'D5  A1:B2' });
        expect(rule.ranges.map((r) => r.ref)).toEqual(['D5', 'A1:B2']);
        expect(rule.ranges[0]).toBeInstanceOf(FRange);
        expect(rule.ranges[0]?.worksheet).toBe(ws);
        expect(ws.cell('B2').dataValidations()[0]).toBe(rule);
    });

    it('x14 的 #REF! 目标没有作用区域，公式中的 #REF! 不影响目标', () => {
        const rule = (target: string) => `<x14:dataValidation type="list">
            <x14:formula1><xm:f>#REF!</xm:f></x14:formula1>
            <xm:sqref>${target}</xm:sqref></x14:dataValidation>`;
        const ws = worksheet(`<extLst>${extension(rule(' #REF! ') + rule('B2'))}</extLst>`);
        const hits = ws.cell('B2').dataValidations();
        const [invalidated, active] = ws.dataValidations();
        expect(invalidated).toMatchObject({
            source: 'x14',
            sqref: ' #REF! ',
            formula1: '#REF!',
            ranges: [],
        });
        expect(hits).toHaveLength(1);
        expect(hits[0]).toBe(active);
        expect(active?.formula1).toBe('#REF!');
    });

    it('x14 解包公式，保留跟踪属性与独立列表文本', () => {
        const ws = worksheet(
            `<extLst>${extension(`<x14:dataValidation ${attributes}>
            <x14:formula1><xm:f>1</xm:f></x14:formula1>
            <x14:formula2><xm:f>10</xm:f></x14:formula2>
            <xm:sqref edited="1" split="0" adjusted="1" adjust="1">C2 C4</xm:sqref>
        </x14:dataValidation>
        <x14:dataValidation type="list">
            <x12ac:list>"Red,Blue","Gold"</x12ac:list><xm:sqref>A1</xm:sqref>
        </x14:dataValidation>`)}</extLst>`,
        );
        const [rule, list] = ws.dataValidations();
        if (rule?.source !== 'x14') throw new Error('缺少扩展规则');
        expectTypeOf(rule.partModel).toEqualTypeOf<X14DataValidation>();
        expect(rule).toMatchObject({ ...explicit, sqref: 'C2 C4' });
        expect(rule.partModel.sqref).toEqual({
            text: 'C2 C4',
            edited: true,
            split: false,
            adjusted: true,
            adjust: true,
        });
        expect(rule.partModel.formula2?.f).toBe('10');
        expect(list).toMatchObject({
            source: 'x14',
            list: '"Red,Blue","Gold"',
            formula1: undefined,
            formula2: undefined,
        });
    });
});

describe('标准数据验证的列表与兼容性分支', () => {
    function standard(content: string, namespace = SPREADSHEET_NS) {
        const ws = worksheet(
            `<dataValidations><dataValidation type="whole" sqref="A2:A4">
            ${content}</dataValidation></dataValidations>`,
            namespace,
        );
        const [rule] = ws.cell('A2').dataValidations();
        if (rule?.source !== 'standard') throw new Error('缺少标准规则');
        return rule;
    }

    it('整数规则保留直接声明的空列表、解码后的列表和后续公式', () => {
        expect(standard('<x12ac:list/>')).toMatchObject({ list: '', partModel: { list: '' } });
        const rule = standard(`<x12ac:list>"A_x002C_B"</x12ac:list>
            <formula1>_x0031_</formula1><formula2>10</formula2>`);
        const values = { list: '"A,B"', formula1: '1', formula2: '10' };
        expect(rule).toMatchObject({
            type: 'whole',
            ...values,
            partModel: { ...values, alternateContent: undefined },
        });
    });

    it.each([
        [SPREADSHEET_NS, SPREADSHEET_STRICT_NS],
        [SPREADSHEET_STRICT_NS, SPREADSHEET_NS],
    ])('按工作表命名空间 %s 和局部前缀绑定选择第一个完全支持的分支', (host, other) => {
        const rule = standard(
            `<mc:AlternateContent xmlns:s="${host}" xmlns:other="${other}">
            <mc:Choice Requires="other"><formula1>1</formula1></mc:Choice>
            <mc:Choice Requires="x12ac alt"><formula1>2</formula1></mc:Choice>
            <mc:Choice xmlns:alt="${X12AC_NS}" Requires=" s  alt ">
                <alt:list>_x0041_</alt:list><formula1>3</formula1><formula2>4</formula2>
            </mc:Choice>
            <mc:Choice Requires="x12ac"><formula1>5</formula1></mc:Choice>
            <mc:Fallback><formula1>6</formula1></mc:Fallback>
        </mc:AlternateContent>`,
            host,
        );
        expect(rule).toMatchObject({ list: 'A', formula1: '3', formula2: '4' });
        const choices = rule.partModel.alternateContent?.choices;
        expect(choices?.map((choice) => choice.formula1)).toEqual(['1', '2', '3', '5']);
        expect(choices?.[2]).toMatchObject({
            requires: ' s  alt ',
            requiresNamespaces: [host, X12AC_NS],
        });
    });

    it('回退分支提供下限，直接声明提供上限', () => {
        const rule = standard(`<mc:AlternateContent>
            <mc:Choice Requires="alt"><formula1>1</formula1></mc:Choice>
            <mc:Fallback><formula1>2</formula1></mc:Fallback>
        </mc:AlternateContent><formula2>10</formula2>`);
        expect(rule).toMatchObject({
            formula1: '2',
            formula2: '10',
            partModel: { formula1: undefined, formula2: '10' },
        });
    });

    it('逐字段合并，分支中的空文本覆盖直接声明，省略的字段沿用直接声明', () => {
        const rule = standard(`<x12ac:list>A</x12ac:list><formula1>1</formula1>
            <mc:AlternateContent><mc:Choice Requires="x12ac">
                <x12ac:list/><formula2>5</formula2>
            </mc:Choice></mc:AlternateContent><formula2>10</formula2>`);
        expect(rule).toMatchObject({
            list: '',
            formula1: '1',
            formula2: '5',
            partModel: { list: 'A', formula1: '1', formula2: '10' },
        });
    });

    const empty = { list: undefined, formula1: undefined, formula2: undefined };
    it.each(['', '<mc:Fallback/>'])('无匹配时区分省略与空回退（%s）', (fallback) => {
        const rule = standard(`<mc:AlternateContent>
            <mc:Choice Requires="alt"><x12ac:list>A</x12ac:list></mc:Choice>
            ${fallback}</mc:AlternateContent>`);
        expect(rule).toMatchObject(empty);
        expect(rule.partModel.alternateContent?.fallback).toStrictEqual(
            fallback ? empty : undefined,
        );
    });

    it('命中空 Choice 时不再选择回退', () => {
        const rule = standard(`<mc:AlternateContent><mc:Choice Requires="x12ac"/>
            <mc:Fallback><formula1>1</formula1></mc:Fallback></mc:AlternateContent>`);
        expect(rule).toMatchObject(empty);
    });
});

describe('数据验证整行与整列覆盖', () => {
    it.each([
        {
            raw: 'B:B',
            refs: ['B1:B1048576'],
            inside: ['B1', 'B2', 'B1048576'],
            outside: ['A1', 'C2'],
        },
        { raw: '3:5', refs: ['A3:XFD5'], inside: ['A3', 'B4', 'XFD5'], outside: ['A2', 'A6'] },
        {
            raw: 'A1  B:B 3:5',
            refs: ['A1', 'B1:B1048576', 'A3:XFD5'],
            inside: ['A1', 'B3', 'XFD5'],
            outside: ['C2'],
        },
    ])('按声明顺序展开 $raw 并按规则去重', ({ raw, refs, inside, outside }) => {
        const ws = worksheet(
            `<dataValidations><dataValidation type="whole" operator="greaterThan" sqref="${raw}"><formula1>0</formula1></dataValidation></dataValidations>`,
        );
        const [rule] = ws.dataValidations();
        expect(rule).toMatchObject({ sqref: raw, formula1: '0' });
        expect(rule?.ranges.map((r) => r.ref)).toEqual(refs);
        for (const addr of inside) expect(ws.cell(addr).dataValidations()).toEqual([rule]);
        for (const addr of outside) expect(ws.cell(addr).dataValidations()).toEqual([]);
    });
    it.each(['B:B', '3:5'])('x14 的 xm:sqref 仍拒绝 %s', (raw) => {
        const ext = extension(
            `<x14:dataValidation><xm:sqref>${raw}</xm:sqref></x14:dataValidation>`,
        );
        expect(() => worksheet(`<extLst>${ext}</extLst>`).dataValidations()).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF' }),
        );
    });
});
