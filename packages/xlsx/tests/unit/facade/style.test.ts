import { strToU8, zipSync } from 'fflate';
import { assert, describe, expect, it } from 'vitest';

import { OFFICE_REL_NS, SPREADSHEET_NS } from '../../../src/common/namespace.js';
import { selectCellStyleIndex } from '../../../src/facade/worksheet/cell-style.js';
import type { FDeclaredStyle, FStyle } from '../../../src/index.js';
import { openWorkbook } from '../../../src/index.js';

function required<T>(value: T | undefined): T {
    assert.isDefined(value);
    return value;
}

function workbook(styles?: string) {
    const relNs = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const sheet = strToU8(`<worksheet xmlns="${SPREADSHEET_NS}">
        <cols><col min="1" max="2" style="0"/><col min="3" max="3"/></cols>
        <sheetData>
            <row r="1" s="0" customFormat="0"><c r="A1" s="0"/><c r="B1"><v>7</v></c></row>
            <row r="2"><c r="A2" s="1"/></row>
        </sheetData>
    </worksheet>`);
    return openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
        </Types>`),
            '_rels/.rels': strToU8(`<Relationships xmlns="${relNs}">
            <Relationship Id="w" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>`),
            'xl/workbook.xml':
                strToU8(`<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
            <sheets><sheet name="One" sheetId="1" r:id="s1"/><sheet name="Two" sheetId="2" r:id="s2"/></sheets>
        </workbook>`),
            'xl/_rels/workbook.xml.rels': strToU8(`<Relationships xmlns="${relNs}">
            <Relationship Id="s1" Type="${OFFICE_REL_NS}/worksheet" Target="one.xml"/>
            <Relationship Id="s2" Type="${OFFICE_REL_NS}/worksheet" Target="two.xml"/>
            ${styles === undefined ? '' : `<Relationship Id="st" Type="${OFFICE_REL_NS}/styles" Target="styles.xml"/>`}
        </Relationships>`),
            'xl/one.xml': sheet,
            'xl/two.xml': sheet,
            ...(styles === undefined
                ? {}
                : {
                      'xl/styles.xml': strToU8(
                          `<styleSheet xmlns="${SPREADSHEET_NS}">${styles}</styleSheet>`,
                      ),
                  }),
        }),
    );
}

describe('坐标样式索引', () => {
    it('省略索引和显式零保持可区分，选择索引无需样式表', () => {
        const ws = required(workbook().worksheetAt(0));
        expect(selectCellStyleIndex(ws.cell('A1'))).toBe(0);
        expect(selectCellStyleIndex(ws.cell('B1'))).toBeUndefined();
        expect(selectCellStyleIndex(ws.cell('A2'))).toBe(1);
        expect(selectCellStyleIndex(ws.cell('B2'))).toBe(0);
        expect(selectCellStyleIndex(ws.cell('C1'))).toBeUndefined();
        expect(selectCellStyleIndex(ws.cell('D3'))).toBeUndefined();
    });
});

describe('直接声明的样式', () => {
    it('显式索引 0 在同一工作簿内共享，省略时不回退到行列样式', () => {
        const xml = '<cellXfs><xf/></cellXfs>';
        const wb = workbook(xml);
        const ws = required(wb.worksheetAt(0));
        const other = required(wb.worksheetAt(1));
        const style: FDeclaredStyle | undefined = ws.cell('A1').declaredStyle();
        expect(style?.index).toBe(0);
        expect(style?.partModel).toBe(wb.parts.styles()?.cellXfs[0]);
        expect(ws.row(1).declaredStyle()).toBe(style);
        expect(ws.col('B').declaredStyle()).toBe(style);
        expect(other.col(1).declaredStyle()).toBe(style);
        expect(workbook(xml).worksheetAt(0)?.row(1).declaredStyle()).not.toBe(style);
        expect(ws.cell('B1').declaredStyle()).toBeUndefined();
        expect(ws.row(2).declaredStyle()).toBeUndefined();
        expect(ws.col('C').declaredStyle()).toBeUndefined();
    });

    it('按显式 ID 读取组件，保留零值、apply 标记和内嵌对象', () => {
        const wb = workbook(`<fonts><font><b/></font></fonts>
            <fills><fill><patternFill patternType="solid"/></fill></fills>
            <borders><border><bottom style="thin"/></border></borders>
            <cellXfs><xf/><xf fontId="0" fillId="0" borderId="0" applyFont="0">
                <alignment horizontal="center"/><protection locked="0"/>
            </xf></cellXfs>`);
        const ws = required(wb.worksheetAt(0));
        const styles = required(wb.parts.styles());
        const style = required(ws.cell('A2').declaredStyle());
        expect(style.index).toBe(1);
        expect(style.partModel.applyFont).toBe(false);
        expect(style.font?.partModel).toBe(styles.fonts[0]);
        expect(style.fill?.partModel).toBe(styles.fills[0]);
        expect(style.border?.partModel).toBe(styles.borders[0]);
        expect(style.alignment?.horizontal).toBe('center');
        expect(style.protection?.locked).toBe(false);
        const empty = required(ws.row(1).declaredStyle());
        expect(empty.font).toBeUndefined();
        expect(empty.fill).toBeUndefined();
        expect(empty.border).toBeUndefined();
    });

    it('损坏的组件仅在读取对应属性时抛错', () => {
        const wb = workbook(
            '<fonts><font><b/></font></fonts><cellXfs><xf fontId="0" fillId="4" borderId="1"/></cellXfs>',
        );
        const ws = required(wb.worksheetAt(0));
        const style = required(ws.col(1).declaredStyle());
        expect(() => style.fill).toThrowError(
            expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/styles.xml' }),
        );
        expect(() => style.border).toThrowError(/borderId/);
        expect(style.font?.bold).toBe(true);
    });

    it('按 numFmtId 查找显式定义，同 ID 多条记录取最后一条声明', () => {
        const wb = workbook(`<numFmts>
            <numFmt numFmtId="203" formatCode="0.0"/>
            <numFmt numFmtId="176" formatCode="0%"/>
            <numFmt numFmtId="203" formatCode="0.00"/>
        </numFmts><cellXfs><xf numFmtId="176"/><xf numFmtId="203"/></cellXfs>`);
        const ws = required(wb.worksheetAt(0));
        expect(ws.row(1).declaredStyle()?.numFmt?.partModel).toBe(wb.parts.styles()?.numFmts[1]);
        const duplicate = required(ws.cell('A2').declaredStyle());
        expect(duplicate.partModel.numFmtId).toBe(203);
        expect(duplicate.numFmt?.partModel).toBe(wb.parts.styles()?.numFmts[2]);
        expect(duplicate.numFmt?.formatCode).toBe('0.00');
        expect(wb.parts.styles()?.numFmts).toHaveLength(3);
    });

    it('无声明时不加载损坏的样式表，显式引用缺少目标时按需报错', () => {
        const ws = required(workbook('<cellXfs/><cellXfs/>').worksheetAt(0));
        expect(ws.cell('B1').value).toBe(7);
        expect(ws.cell('B1').declaredStyle()).toBeUndefined();
        expect(ws.cell('D5').declaredStyle()).toBeUndefined();
        expect(ws.row(5).declaredStyle()).toBeUndefined();
        expect(ws.col(5).declaredStyle()).toBeUndefined();
        expect(() => ws.row(1).declaredStyle()).toThrowError(
            expect.objectContaining({ code: 'INVALID_STYLES' }),
        );
        expect(() => workbook().worksheetAt(0)?.col(1).declaredStyle()).toThrowError(
            expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/one.xml' }),
        );
        const short = required(workbook('<cellXfs><xf/></cellXfs>').worksheetAt(0));
        expect(() => short.cell('A2').declaredStyle()).toThrowError('cellXfs[1]');
    });
});

describe('单元格坐标样式', () => {
    it('同一工作簿按 XF 共享坐标样式，直接查询仍保留缺失状态', () => {
        const xml = `<fonts><font><b/></font></fonts>
            <fills><fill><patternFill patternType="solid"/></fill></fills>
            <borders><border><bottom style="thin"/></border></borders>
            <cellXfs><xf/><xf numFmtId="2"/></cellXfs>`;
        const wb = workbook(xml);
        const ws = required(wb.worksheetAt(0));
        const style: FStyle = required(ws.cell('B1').style());
        expect(style.index).toBe(0);
        expect(style.partModel).toBe(wb.parts.styles()?.cellXfs[0]);
        expect(style.partModel.fontId).toBeUndefined();
        expect(style.font?.bold).toBe(true);
        expect(style.fill?.patternType).toBe('solid');
        expect(style.border?.bottom?.style).toBe('thin');
        expect(style.numFmt.id).toBe(0);
        expect(style.numFmt.formatCode).toBe('General');
        expect(style.numFmt.partModel).toBeUndefined();
        expect(ws.cell('A1').declaredStyle()?.numFmt).toBeUndefined();
        expect(style.alignment).toBeUndefined();
        expect(style.protection).toBeUndefined();
        expect(ws.cell('A1').declaredStyle()?.font).toBeUndefined();
        expect(ws.cell('A1').style()).toBe(style);
        expect(wb.worksheetAt(1)?.cell('D3').style()).toBe(style);
        expect(workbook(xml).worksheetAt(0)?.cell('A1').style()).not.toBe(style);
        expect(ws.cell('A2').style()?.numFmt.id).toBe(2);
        expect(ws.cell('A2').style()?.numFmt.formatCode).toBe('0.00');
    });

    it.each([undefined, '<cellXfs/>'])(
        '缺失隐式默认时返回 undefined，显式引用断开时报告工作表路径 (%s)',
        (xml) => {
            const ws = required(workbook(xml).worksheetAt(0));
            expect(ws.cell('B1').style()).toBeUndefined();
            expect(ws.cell('D3').style()).toBeUndefined();
            for (const ref of ['A1', 'B2', 'A2']) {
                expect(() => ws.cell(ref).style()).toThrowError(
                    expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/one.xml' }),
                );
            }
        },
    );

    it('缺失组件集合时只对显式引用报错，访问其他属性不触发错误', () => {
        const ws = required(
            workbook(
                '<cellXfs><xf/><xf fontId="0" borderId="1" fillId="2"/></cellXfs>',
            ).worksheetAt(0),
        );
        const base = required(ws.cell('A1').style());
        expect(base.font).toBeUndefined();
        expect(base.border).toBeUndefined();
        expect(base.fill).toBeUndefined();
        const broken = required(ws.cell('A2').style());
        expect(broken.numFmt.id).toBe(0);
        for (const field of ['font', 'fill', 'border'] as const) {
            expect(() => broken[field]).toThrowError(
                expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/styles.xml' }),
            );
        }
    });

    it('按选中的 ID 解析数字格式，重复编号取最后一条并保留原始标记', () => {
        const wb = workbook(`<numFmts><numFmt numFmtId="174" formatCode="0.0"/>
            <numFmt numFmtId="175" formatCode="0.0"/><numFmt numFmtId="175" formatCode="0.00"/></numFmts>
            <fonts><font><i/></font></fonts><cellXfs><xf numFmtId="174"/>
            <xf numFmtId="175" fontId="0" applyFont="0"><protection locked="0"/></xf></cellXfs>`);
        const ws = required(wb.worksheetAt(0));
        expect(ws.cell('D3').style()?.numFmt.partModel).toBe(wb.parts.styles()?.numFmts[0]);
        const style = required(ws.cell('A2').style());
        expect(style.protection?.locked).toBe(false);
        expect(style.font?.italic).toBe(true);
        expect(style.numFmt.id).toBe(175);
        expect(style.numFmt.partModel).toBe(wb.parts.styles()?.numFmts[2]);
        expect(style.numFmt.formatCode).toBe('0.00');
    });
});

describe('工作簿默认与命名样式', () => {
    const invalid = expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/styles.xml' });
    it.each([undefined, '<cellXfs/>'])('缺少格式表或默认 XF 时不构造记录 (%s)', (xml) => {
        const wb = workbook(xml);
        expect(wb.defaultStyle()).toBeUndefined();
        expect(wb.namedStyles()).toEqual([]);
        expect(wb.namedStyle('Normal')).toBeUndefined();
        expect(wb.normalStyle()).toBeUndefined();
        expect(() => wb.worksheetAt(0)?.cell('A1').style()).toThrow(/cellXfs\[0\]/);
    });
    it('命名样式按名称区分 Kısa 和 Kisa', () => {
        const wb = workbook(`<cellStyleXfs><xf/><xf/></cellStyleXfs>
            <cellStyles><cellStyle name="Kısa" xfId="0"/><cellStyle name="Kisa" xfId="1"/></cellStyles>`);
        expect(wb.namedStyle('KıSA')?.name).toBe('Kısa');
        expect(wb.namedStyle('KISA')?.name).toBe('Kisa');
    });

    it('命名样式独立于默认单元格记录，保留文件顺序、隐藏项和原始名称', () => {
        const wb = workbook(`<cellStyleXfs><xf/><xf/><xf/></cellStyleXfs>
            <cellStyles><cellStyle name=" Probe " xfId="1" hidden="1"/>
            <cellStyle xfId="2"/><cellStyle name="常规" xfId="0" builtinId="0"/></cellStyles>`);
        const list = wb.namedStyles();
        expect(wb.defaultStyle()).toBeUndefined();
        expect(list.map((item) => item.name)).toEqual([' Probe ', undefined, '常规']);
        expect(list[0]?.partModel).toBe(wb.parts.styles()?.cellStyles[0]);
        expect(list[0]?.partModel.hidden).toBe(true);
        expect(wb.namedStyle(' pRoBe ')).toBe(list[0]);
        expect(wb.namedStyle('Probe')).toBeUndefined();
        expect(wb.namedStyle('')).toBeUndefined();
        expect(wb.namedStyle('Normal')).toBeUndefined();
        expect(wb.normalStyle()).toBe(list[2]);
    });
    it('跨表共享查询结果，按坐标选中的列和显式行列样式均可反查', () => {
        const xml = `<cellStyleXfs><xf/><xf/></cellStyleXfs><cellXfs><xf xfId="1"/><xf xfId="0"/></cellXfs>
        <cellStyles><cellStyle name="Normal" xfId="1"/><cellStyle xfId="0" hidden="1"/></cellStyles>`;
        const wb = workbook(xml);
        const ws = required(wb.worksheet('One'));
        const named = required(wb.namedStyle('normal'));
        expect(wb.normalStyle()).toBeUndefined();
        expect(wb.defaultStyle()).toBe(ws.cell('A1').style());
        expect(wb.defaultStyle()).toBe(wb.worksheet('Two')?.cell('B1').style());
        expect(ws.row(1).declaredStyle()?.namedStyle).toBe(named);
        expect(ws.col('B').declaredStyle()?.namedStyle).toBe(named);
        expect(ws.cell('B2').declaredStyle()).toBeUndefined();
        expect(ws.cell('B2').style()?.namedStyle).toBe(named);
        expect(ws.cell('A2').style()?.namedStyle).toBe(wb.namedStyles()[1]);
        expect(workbook(xml).namedStyle('Normal')).not.toBe(named);
    });
    it('命名样式只读取显式组件，保留开关与省略的 ID', () => {
        const wb = workbook(`<numFmts><numFmt numFmtId="180" formatCode="0.000"/></numFmts>
        <fonts><font><b/></font></fonts><fills><fill><patternFill patternType="solid"/></fill></fills>
        <borders><border><bottom style="thin"/></border></borders>
        <cellStyleXfs><xf/><xf fontId="0" fillId="0" borderId="0" numFmtId="180" applyFill="0">
        <alignment horizontal="center"/><protection locked="0"/></xf></cellStyleXfs>
        <cellStyles><cellStyle name="Empty" xfId="0"/><cellStyle name="Full" xfId="1"/></cellStyles>`);
        const empty = required(wb.namedStyle('Empty'));
        for (const key of ['font', 'fill', 'border', 'alignment', 'protection', 'numFmt'] as const)
            expect(empty[key]).toBeUndefined();
        const full = required(wb.namedStyle('Full'));
        const styles = required(wb.parts.styles());
        expect(full.xf).toBe(styles.cellStyleXfs[1]);
        expect(full.xf.applyFill).toBe(false);
        expect(full.font?.partModel).toBe(styles.fonts[0]);
        expect(full.fill?.partModel).toBe(styles.fills[0]);
        expect(full.border?.partModel).toBe(styles.borders[0]);
        expect(full.numFmt?.id).toBe(180);
        expect(full.numFmt?.partModel).toBe(styles.numFmts[0]);
        expect(full.alignment?.horizontal).toBe('center');
        expect(full.protection?.locked).toBe(false);
    });
    it('名称、内建编号和 XF 的歧义按查询维度隔离', () => {
        const wb =
            workbook(`<cellStyleXfs><xf/><xf/><xf/></cellStyleXfs><cellXfs><xf/><xf xfId="1"/></cellXfs>
        <cellStyles><cellStyle name="Test" xfId="0" builtinId="0"/><cellStyle name="TEST" xfId="1"/>
        <cellStyle name="Other" xfId="2" builtinId="0"/></cellStyles>`);
        expect(() => wb.namedStyle('test')).toThrowError(invalid);
        expect(() => wb.normalStyle()).toThrowError(invalid);
        expect(wb.namedStyles()).toHaveLength(3);
        expect(wb.defaultStyle()?.namedStyle?.name).toBe('Test');
        expect(wb.worksheetAt(0)?.cell('A2').declaredStyle()?.namedStyle?.name).toBe('TEST');
        expect(wb.namedStyle('Other')?.xfId).toBe(2);
    });
    it('省略 xfId 不强制存在索引 0，显式引用越界只在反查时失败', () => {
        const wb = workbook('<cellXfs><xf/><xf xfId="0"/></cellXfs>');
        expect(wb.defaultStyle()?.namedStyle).toBeUndefined();
        const cell = required(wb.worksheetAt(0)).cell('A2');
        expect(cell.style()?.numFmt.id).toBe(0);
        expect(() => cell.style()?.namedStyle).toThrowError(invalid);
        expect(() => cell.declaredStyle()?.namedStyle).toThrowError(invalid);
        const orphan = workbook(
            '<cellStyleXfs><xf/></cellStyleXfs><cellXfs><xf xfId="0"/></cellXfs>',
        );
        expect(orphan.defaultStyle()?.namedStyle).toBeUndefined();
    });
    it('越界命名引用可枚举，损坏组件按属性报错，重复数字格式取最后一条', () => {
        const wb =
            workbook(`<numFmts><numFmt numFmtId="170" formatCode="0"/><numFmt numFmtId="170" formatCode="0.0"/></numFmts>
        <cellStyleXfs><xf fontId="2" fillId="3" borderId="4" numFmtId="170"/></cellStyleXfs><cellXfs><xf/></cellXfs>
        <cellStyles><cellStyle name="Broken" xfId="9"/><cellStyle name="Test" xfId="0"/></cellStyles>`);
        const broken = required(wb.namedStyle('Broken'));
        expect(broken).toBe(wb.namedStyles()[0]);
        expect(broken.xfId).toBe(9);
        expect(() => broken.xf).toThrowError(invalid);
        expect(() => broken.alignment).toThrowError(invalid);
        expect(() => broken.protection).toThrowError(invalid);
        expect(() => broken.font).toThrow(/cellStyleXfs\[9\]/);
        const named = required(wb.defaultStyle()?.namedStyle);
        expect(named.numFmt?.id).toBe(170);
        expect(named.numFmt?.formatCode).toBe('0.0');
        expect(named.numFmt?.partModel).toBe(wb.parts.styles()?.numFmts[1]);
        for (const key of ['font', 'fill', 'border'] as const)
            expect(() => named[key]).toThrowError(invalid);
        expect(() => named.fill).toThrow(/cellStyleXfs\[0\].fillId=3/);
    });
});

describe('数字格式', () => {
    it('同一工作簿按 ID 共享格式，省略和显式 0 只在基础样式上等价', () => {
        const xml = `<cellStyleXfs><xf numFmtId="0"/></cellStyleXfs>
            <cellXfs><xf/><xf numFmtId="0"/></cellXfs>
            <cellStyles><cellStyle name="Normal" builtinId="0" xfId="0"/></cellStyles>`;
        const wb = workbook(xml);
        const ws = required(wb.worksheetAt(0));
        const format = required(wb.defaultStyle()).numFmt;
        expect(format.id).toBe(0);
        expect(format.formatCode).toBe('General');
        expect(ws.cell('A1').declaredStyle()?.numFmt).toBeUndefined();
        expect(ws.cell('A2').declaredStyle()?.numFmt).toBe(format);
        expect(ws.cell('A2').style()?.numFmt).toBe(format);
        expect(wb.normalStyle()?.numFmt).toBe(format);
        expect(workbook(xml).defaultStyle()?.numFmt).not.toBe(format);
    });

    it('保留空格式串与未知编号，省略的声明不读取编号 0 的定义', () => {
        const wb = workbook(`<numFmts><numFmt numFmtId="0" formatCode=""/></numFmts>
            <cellXfs><xf/><xf numFmtId="200"/></cellXfs>`);
        const ws = required(wb.worksheetAt(0));
        expect(ws.row(1).declaredStyle()?.numFmt).toBeUndefined();
        expect(wb.defaultStyle()?.numFmt.formatCode).toBe('');
        const unknown = required(ws.cell('A2').declaredStyle()?.numFmt);
        expect(unknown.id).toBe(200);
        expect(unknown.formatCode).toBeUndefined();
        expect(unknown.partModel).toBeUndefined();
    });

    it('显式定义优先于通用内建格式，重复定义取最后一条且不回退，地区编号也能显式声明', () => {
        const wb = workbook(`<numFmts>
            <numFmt numFmtId="2" formatCode="0"/><numFmt numFmtId="2" formatCode="0.0"/>
            <numFmt numFmtId="27" formatCode="yyyy"/>
        </numFmts><cellXfs><xf numFmtId="2"/><xf numFmtId="27"/></cellXfs>`);
        const ws = required(wb.worksheetAt(0));
        const fmt = required(ws.col('A').declaredStyle()?.numFmt);
        expect(fmt.id).toBe(2);
        expect(fmt.formatCode).toBe('0.0');
        expect(fmt.partModel).toBe(wb.parts.styles()?.numFmts[1]);
        expect(ws.cell('A2').style()?.numFmt.formatCode).toBe('yyyy');
    });
});

describe('工作簿内的字体与颜色', () => {
    function fontColor(attrs: string, colors = '') {
        const wb = workbook(`<fonts><font><color ${attrs}/></font></fonts>
            <cellXfs><xf/></cellXfs>${colors}`);
        return required(wb.defaultStyle()?.font?.color);
    }

    it('默认、显式与命名样式复用同一个字体，保留显式 false 和省略状态', () => {
        const xml = `<fonts><font><name val="Arial"/><b val="0"/><u val="double"/>
            <sz val="11.5"/><color rgb="00aBcDeF"/><vertAlign val="superscript"/><scheme val="minor"/></font></fonts>
            <cellStyleXfs><xf fontId="0"/></cellStyleXfs>
            <cellXfs><xf/><xf fontId="0"/></cellXfs>
            <cellStyles><cellStyle name="Demo" xfId="0"/></cellStyles>`;
        const wb = workbook(xml);
        const ws = required(wb.worksheetAt(0));
        const font = required(wb.defaultStyle()?.font);
        expect(font).toMatchObject({
            name: 'Arial',
            size: 11.5,
            bold: false,
            italic: undefined,
            strike: undefined,
            underline: 'double',
            vertAlign: 'superscript',
            scheme: 'minor',
        });
        expect(font.partModel).toBe(wb.parts.styles()?.fonts[0]);
        expect(font.color?.partModel).toBe(font.partModel.color);
        expect(font.color?.partModel.rgb).toBe('00aBcDeF');
        expect(font.color?.rgb).toBe('ABCDEF');
        expect(ws.cell('A1').declaredStyle()?.font).toBeUndefined();
        expect(ws.cell('A2').declaredStyle()?.font).toBe(font);
        expect(wb.namedStyle('Demo')?.font).toBe(font);
        expect(workbook(xml).defaultStyle()?.font).not.toBe(font);
    });

    it.each([
        ['rgb="FF000000" tint="0.5"', '808080'],
        ['rgb="FFFFFFFF" tint="-0.5"', '808080'],
        ['rgb="FF808080" tint="-0.25"', '606060'],
        ['rgb="FFff0000" tint="0.5"', 'FF8080'],
        ['rgb="FF0B0000" tint="0.5"', 'FF0606'],
        ['rgb="FFF4FFFF" tint="-0.5"', '00FAFA'],
        ['rgb="FF000000" tint="0.49999999999999994"', '7F7F7F'],
        ['rgb="FF000000" tint="1e-7"', '000000'],
        ['rgb="FF156082" tint="0.4"', '46B1E1'],
        ['rgb="FF156082" tint="-0.5"', '0B3041'],
        ['rgb="FF156082" tint="0"', '156082'],
        ['rgb="FF123456" tint="-1"', '000000'],
        ['rgb="FF123456" tint="1"', 'FFFFFF'],
        ['indexed="0"', '000000'],
        ['indexed="63"', '333333'],
        ['indexed="10" tint="0.4"', 'FF6666'],
        ['rgb="FF123456" auto="0"', '123456'],
        ['auto="1" rgb="FFFF0000"', 'FF0000'],
        ['auto="1" rgb="FFFF0000" tint="0.5"', 'FF8080'],
    ])('按声明和 HLS 亮度解析 %s', (attrs, expected) => {
        expect(fontColor(attrs).rgb).toBe(expected);
    });

    it.each([
        '',
        'auto="1"',
        'auto="0"',
        'indexed="64"',
        'indexed="65"',
        'theme="0"',
        'rgb="FFFF0000" theme="4"',
        'auto="1" rgb="FFFF0000" indexed="10"',
        'auto="1" rgb="FFFF0000" theme="4"',
        'auto="1" indexed="1"',
        'tint="1"',
    ])('没有唯一可确定的基色时保留声明 %s', (attrs) => {
        const color = fontColor(attrs);
        expect(color.partModel).toBeDefined();
        expect(color.rgb).toBeUndefined();
    });

    it('部分自定义调色板按零基取色、越出部分回退默认调色板，缺少 rgb 不回退，非法索引只在读取 rgb 时报错', () => {
        const colors =
            '<colors><indexedColors><rgbColor rgb="ff1122aa"/><rgbColor/></indexedColors></colors>';
        expect(fontColor('indexed="0"', colors).rgb).toBe('1122AA');
        expect(fontColor('indexed="1"', colors).rgb).toBeUndefined();
        expect(fontColor('indexed="2"', colors).rgb).toBe('FF0000');
        expect(fontColor('indexed="10"', colors).rgb).toBe('FF0000');
        expect(fontColor('indexed="10" tint="0.4"', colors).rgb).toBe('FF6666');
        expect(fontColor('indexed="63"', colors).rgb).toBe('333333');
        expect(fontColor('indexed="64"', colors).rgb).toBeUndefined();
        expect(fontColor('indexed="65"', colors).rgb).toBeUndefined();
        for (const color of [
            fontColor('indexed="66"', colors),
            fontColor('indexed="66"'),
            fontColor('theme="12"'),
        ]) {
            expect(() => color.rgb).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_STYLES',
                    path: '/xl/styles.xml',
                }),
            );
        }
    });

    it('填充前景在部分自定义调色板回退和 auto="1" 与 rgb 共存时均解析出正确颜色', () => {
        const wb = workbook(`
            <fills>
                <fill><patternFill patternType="none"/></fill>
                <fill><patternFill patternType="gray125"/></fill>
                <fill><patternFill patternType="solid"><fgColor indexed="10"/><bgColor indexed="64"/></patternFill></fill>
                <fill><patternFill patternType="solid"><fgColor auto="1" rgb="FFFF0000"/><bgColor indexed="64"/></patternFill></fill>
            </fills>
            <cellXfs><xf fillId="2" applyFill="1"/><xf fillId="3" applyFill="1"/></cellXfs>
            <colors><indexedColors><rgbColor rgb="00112233"/></indexedColors></colors>`);
        const ws = required(wb.worksheetAt(0));
        expect(ws.cell('A1').style()?.fill?.fgColor?.rgb).toBe('FF0000');
        expect(ws.cell('A1').style()?.fill?.bgColor?.rgb).toBeUndefined();
        expect(ws.cell('A2').style()?.fill?.fgColor?.rgb).toBe('FF0000');
        expect(ws.cell('A2').style()?.fill?.fgColor?.partModel).toMatchObject({
            auto: true,
            rgb: 'FFFF0000',
        });
    });
});

describe('填充和边框门面', () => {
    it('同一条记录在单元格、行列、默认和命名样式间复用，省略引用的直接样式保持为空', () => {
        const wb = workbook(`
          <fills><fill><patternFill patternType="solid"><fgColor indexed="10"/></patternFill></fill></fills>
          <borders><border><left style="thin"><color rgb="FF0000FF"/></left></border></borders>
          <cellStyleXfs><xf fillId="0" borderId="0"/></cellStyleXfs>
          <cellXfs><xf fillId="0" borderId="0"/><xf/></cellXfs>
          <cellStyles><cellStyle name="Probe" xfId="0"/></cellStyles>`);
        const ws = required(wb.worksheetAt(0));
        const base = required(wb.defaultStyle());
        expect(base.fill?.fgColor?.rgb).toBe('FF0000');
        expect(base.border?.left?.color?.rgb).toBe('0000FF');
        for (const s of [
            ws.row(1).declaredStyle(),
            ws.col('A').declaredStyle(),
            ws.cell('A1').declaredStyle(),
            ws.cell('A2').style(),
            wb.namedStyle('Probe'),
        ]) {
            expect(s?.fill).toBe(base.fill);
            expect(s?.border).toBe(base.border);
        }
        const direct = required(ws.cell('A2').declaredStyle());
        expect(direct.fill).toBeUndefined();
        expect(direct.border).toBeUndefined();
    });

    it('路径渐变保留四边、色标顺序和声明，仅查询 rgb 时检查颜色引用', () => {
        const wb = workbook(`
          <fills><fill><gradientFill type="path" left="0.2" right="0.4" top="0.1" bottom="0.3">
            <stop position="0"><color rgb="FFFF0000" tint="0.5"/></stop>
            <stop position="0.6"><color indexed="12"/></stop>
            <stop position="1"><color theme="12"/></stop>
          </gradientFill></fill></fills><cellXfs><xf fillId="0"/></cellXfs>`);
        const fill = required(wb.defaultStyle()?.fill);
        expect(fill.patternType).toBeUndefined();
        expect(fill.fgColor).toBeUndefined();
        expect(fill.bgColor).toBeUndefined();
        const gradient = required(fill.gradient);
        expect(gradient.partModel).toBe(fill.partModel.gradientFill);
        expect(gradient).toMatchObject({
            type: 'path',
            left: 0.2,
            right: 0.4,
            top: 0.1,
            bottom: 0.3,
            degree: undefined,
        });
        expect(gradient.stops.map((s) => s.position)).toEqual([0, 0.6, 1]);
        expect(gradient.stops[0]?.partModel).toBe(gradient.partModel.stops[0]);
        expect(gradient.stops[0]?.color.partModel).toBe(gradient.partModel.stops[0]?.color);
        expect(gradient.stops[0]?.color.rgb).toBe('FF8080');
        expect(gradient.stops[1]?.color.rgb).toBe('0000FF');
        expect(() => gradient.stops[2]?.color.rgb).toThrow(/theme=12/);
    });

    it('保留空填充与省略的渐变类型', () => {
        const wb = workbook(`<fills><fill/><fill><gradientFill degree="45">
            <stop position="0"><color auto="1"/></stop><stop position="1"><color theme="4"/></stop>
          </gradientFill></fill></fills><cellXfs><xf fillId="0"/><xf fillId="1"/></cellXfs>`);
        expect(wb.defaultStyle()?.fill).toMatchObject({
            patternType: undefined,
            gradient: undefined,
        });
        const gradient = required(wb.worksheetAt(0)?.cell('A2').style()?.fill?.gradient);
        expect(gradient.type).toBeUndefined();
        expect(gradient.degree).toBe(45);
        expect(gradient.stops.map((stop) => stop.color.rgb)).toEqual([undefined, undefined]);
    });

    it('区分缺少侧边、空侧边、显式 none 和仅有颜色，保留逻辑边和内部线', () => {
        const wb = workbook(`<borders><border outline="0" diagonalUp="0" diagonalDown="1">
          <start style="hair"/><end style="double"/><top/><bottom style="none"/>
          <diagonal><color rgb="FF123456"/></diagonal>
          <vertical style="dotted"><color indexed="66"/></vertical><horizontal style="thin"/>
        </border></borders><cellXfs><xf borderId="0"/></cellXfs>`);
        const b = required(wb.defaultStyle()?.border);
        expect(b.left).toBeUndefined();
        expect(b.right).toBeUndefined();
        expect(b.start?.partModel).toBe(b.partModel.start);
        expect(b.start).toMatchObject({ style: 'hair', hasLine: true });
        expect(b.end).toMatchObject({ style: 'double', hasLine: true });
        expect(b.top).toMatchObject({ style: undefined, hasLine: false });
        expect(b.bottom).toMatchObject({ style: 'none', hasLine: false });
        expect(b.diagonal?.hasLine).toBe(false);
        expect(b.diagonal?.color?.rgb).toBe('123456');
        expect([b.outline, b.diagonalUp, b.diagonalDown]).toEqual([false, false, true]);
        expect(b.horizontal?.style).toBe('thin');
        expect(b.vertical?.hasLine).toBe(true);
        expect(() => b.vertical?.color?.rgb).toThrow(/indexed=66/);
    });
});

describe('XF 内嵌的对齐与保护', () => {
    it('区分省略节点与空节点，不从其他 XF 补全属性', () => {
        const wb =
            workbook(`<cellStyleXfs><xf><alignment wrapText="1"/><protection locked="1"/></xf></cellStyleXfs>
            <cellXfs><xf xfId="0"/><xf xfId="0"><alignment/><protection/></xf></cellXfs>`);
        const base = required(wb.defaultStyle());
        expect(base.alignment).toBeUndefined();
        expect(base.protection).toBeUndefined();
        const cell = required(wb.worksheetAt(0)).cell('A2');
        const style = required(cell.style());
        const alignment = required(style.alignment);
        const protection = required(style.protection);
        expect(alignment.partModel).toBe(required(style.partModel.alignment));
        expect(protection.partModel).toBe(required(style.partModel.protection));
        expect(alignment.wrapText).toBeUndefined();
        expect(alignment.readingOrder).toBeUndefined();
        expect(protection.locked).toBeUndefined();
        expect(protection.hidden).toBeUndefined();
        expect(cell.declaredStyle()?.alignment).toBe(alignment);
        expect(cell.declaredStyle()?.protection).toBe(protection);
    });

    it.each([0, 1, 2])('readingOrder=%i 保留数字编码、显式零和布尔值', (readingOrder) => {
        const wb = workbook(`<cellXfs><xf applyAlignment="0" applyProtection="0">
            <alignment horizontal="distributed" vertical="justify" textRotation="0" wrapText="0"
              indent="0" relativeIndent="-2" justifyLastLine="1" shrinkToFit="0" readingOrder="${readingOrder}"/>
            <protection locked="1" hidden="0"/>
        </xf></cellXfs>`);
        const ws = required(wb.worksheetAt(0));
        const base = required(wb.defaultStyle());
        expect(base.alignment).toMatchObject({
            horizontal: 'distributed',
            vertical: 'justify',
            textRotation: 0,
            wrapText: false,
            indent: 0,
            relativeIndent: -2,
            justifyLastLine: true,
            shrinkToFit: false,
            readingOrder,
        });
        expect(base.protection).toMatchObject({ locked: true, hidden: false });
        for (const style of [
            ws.row(1).declaredStyle(),
            ws.col('B').declaredStyle(),
            ws.cell('A1').style(),
        ]) {
            expect(style?.alignment?.partModel).toBe(required(base.partModel.alignment));
            expect(style?.protection?.partModel).toBe(required(base.partModel.protection));
        }
    });

    it('命名样式按 cellStyleXfs 查询，保留与单元格不同的原始声明', () => {
        const wb =
            workbook(`<cellStyleXfs><xf><alignment textRotation="255"/><protection hidden="0"/></xf></cellStyleXfs>
            <cellXfs><xf xfId="0"><alignment textRotation="120"/><protection locked="0"/></xf></cellXfs>
            <cellStyles><cellStyle name="Probe" xfId="0"/></cellStyles>`);
        const base = required(wb.defaultStyle());
        const named = required(base.namedStyle);
        expect(base.alignment?.textRotation).toBe(120);
        expect(base.protection).toMatchObject({ locked: false, hidden: undefined });
        expect(named.alignment?.textRotation).toBe(255);
        expect(named.protection).toMatchObject({ locked: undefined, hidden: false });
        expect(named.alignment?.partModel).toBe(required(named.xf.alignment));
        expect(named.protection?.partModel).toBe(required(named.xf.protection));
        expect(named.alignment).toBe(wb.namedStyle('Probe')?.alignment);
        expect(named.protection).toBe(wb.namedStyle('Probe')?.protection);
    });
});

it.each(['', '   '])('样式颜色 rgb="%s" 保留原文，以黑色为基色应用 tint', (rawValue) => {
    const wb = workbook(`
        <fonts><font><color rgb="${rawValue}"/></font><font><color indexed="0"/></font></fonts>
        <fills><fill><patternFill patternType="solid"><fgColor rgb="${rawValue}" tint="0.5"/></patternFill></fill></fills>
        <cellXfs><xf fontId="0" fillId="0" applyFont="1" applyFill="1"/><xf fontId="1" applyFont="1"/></cellXfs>
        <colors><indexedColors><rgbColor rgb="${rawValue}"/></indexedColors></colors>`);
    const ws = required(wb.worksheetAt(0));
    const style = ws.cell('A1').style();
    expect(style?.font?.color?.partModel.rgb).toBe(rawValue);
    expect(style?.font?.color?.rgb).toBe('000000');
    expect(style?.fill?.fgColor?.partModel.rgb).toBe(rawValue);
    expect(style?.fill?.fgColor?.rgb).toBe('808080');
    expect(ws.cell('A2').style()?.font?.color?.rgb).toBe('000000');
    expect(wb.parts.styles()?.diagnostics).toEqual(
        ['color', 'fgColor', 'rgbColor'].map((element) => ({
            code: 'INVALID_VALUE',
            path: '/xl/styles.xml',
            element,
            attribute: 'rgb',
            rawValue,
            message: `Empty rgb "${rawValue}" on <${element}> in /xl/styles.xml`,
        })),
    );
    expect(wb.diagnostics()).toEqual(wb.parts.styles()?.diagnostics);
});
