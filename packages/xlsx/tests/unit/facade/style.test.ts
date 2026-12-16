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
        expect(style.font).toBe(styles.fonts[0]);
        expect(style.fill).toBe(styles.fills[0]);
        expect(style.border).toBe(styles.borders[0]);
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
        expect(style.font?.b).toBe(true);
    });

    it('按 numFmtId 查找显式定义，同 ID 多条记录只影响该 ID 的查询', () => {
        const wb = workbook(`<numFmts>
            <numFmt numFmtId="203" formatCode="0.0"/>
            <numFmt numFmtId="176" formatCode="0%"/>
            <numFmt numFmtId="203" formatCode="0.00"/>
        </numFmts><cellXfs><xf numFmtId="176"/><xf numFmtId="203"/></cellXfs>`);
        const ws = required(wb.worksheetAt(0));
        expect(ws.row(1).declaredStyle()?.numFmt).toBe(wb.parts.styles()?.numFmts[1]);
        const ambiguous = required(ws.cell('A2').declaredStyle());
        expect(ambiguous.partModel.numFmtId).toBe(203);
        expect(() => ambiguous.numFmt).toThrowError(/numFmtId=203/);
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
        expect(style.font?.b).toBe(true);
        expect(style.fill?.patternFill?.patternType).toBe('solid');
        expect(style.border?.bottom?.style).toBe('thin');
        expect(style.numFmtId).toBe(0);
        expect(style.numFmt).toBeUndefined();
        expect(style.alignment).toBeUndefined();
        expect(style.protection).toBeUndefined();
        expect(ws.cell('A1').declaredStyle()?.font).toBeUndefined();
        expect(ws.cell('A1').style()).toBe(style);
        expect(wb.worksheetAt(1)?.cell('D3').style()).toBe(style);
        expect(workbook(xml).worksheetAt(0)?.cell('A1').style()).not.toBe(style);
        expect(ws.cell('A2').style()?.numFmtId).toBe(2);
        expect(ws.cell('A2').style()?.numFmt).toBeUndefined();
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
        expect(broken.numFmtId).toBe(0);
        for (const field of ['font', 'fill', 'border'] as const) {
            expect(() => broken[field]).toThrowError(
                expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/styles.xml' }),
            );
        }
    });

    it('按选中的 ID 延迟检查数字格式，保留原始标记', () => {
        const wb = workbook(`<numFmts><numFmt numFmtId="174" formatCode="0.0"/>
            <numFmt numFmtId="175" formatCode="0.0"/><numFmt numFmtId="175" formatCode="0.00"/></numFmts>
            <fonts><font><i/></font></fonts><cellXfs><xf numFmtId="174"/>
            <xf numFmtId="175" fontId="0" applyFont="0"><protection locked="0"/></xf></cellXfs>`);
        const ws = required(wb.worksheetAt(0));
        expect(ws.cell('D3').style()?.numFmt).toBe(wb.parts.styles()?.numFmts[0]);
        const style = required(ws.cell('A2').style());
        expect(style.protection?.locked).toBe(false);
        expect(style.font?.i).toBe(true);
        expect(style.numFmtId).toBe(175);
        expect(() => style.numFmt).toThrowError(/numFmtId=175/);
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
        for (const key of [
            'font',
            'fill',
            'border',
            'alignment',
            'protection',
            'numFmtId',
            'numFmt',
        ] as const)
            expect(empty[key]).toBeUndefined();
        const full = required(wb.namedStyle('Full'));
        const styles = required(wb.parts.styles());
        expect(full.xf).toBe(styles.cellStyleXfs[1]);
        expect(full.xf.applyFill).toBe(false);
        expect(full.font).toBe(styles.fonts[0]);
        expect(full.fill).toBe(styles.fills[0]);
        expect(full.border).toBe(styles.borders[0]);
        expect(full.numFmtId).toBe(180);
        expect(full.numFmt).toBe(styles.numFmts[0]);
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
        expect(cell.style()?.numFmtId).toBe(0);
        expect(() => cell.style()?.namedStyle).toThrowError(invalid);
        expect(() => cell.declaredStyle()?.namedStyle).toThrowError(invalid);
        const orphan = workbook(
            '<cellStyleXfs><xf/></cellStyleXfs><cellXfs><xf xfId="0"/></cellXfs>',
        );
        expect(orphan.defaultStyle()?.namedStyle).toBeUndefined();
    });
    it('越界命名引用可枚举，损坏组件与重复数字格式按属性报错', () => {
        const wb =
            workbook(`<numFmts><numFmt numFmtId="170" formatCode="0"/><numFmt numFmtId="170" formatCode="0.0"/></numFmts>
        <cellStyleXfs><xf fontId="2" fillId="3" borderId="4" numFmtId="170"/></cellStyleXfs><cellXfs><xf/></cellXfs>
        <cellStyles><cellStyle name="Broken" xfId="9"/><cellStyle name="Test" xfId="0"/></cellStyles>`);
        const broken = required(wb.namedStyle('Broken'));
        expect(broken).toBe(wb.namedStyles()[0]);
        expect(broken.xfId).toBe(9);
        expect(() => broken.xf).toThrowError(invalid);
        expect(() => broken.font).toThrow(/cellStyleXfs\[9\]/);
        const named = required(wb.defaultStyle()?.namedStyle);
        expect(named.numFmtId).toBe(170);
        for (const key of ['font', 'fill', 'border', 'numFmt'] as const)
            expect(() => named[key]).toThrowError(invalid);
        expect(() => named.fill).toThrow(/cellStyleXfs\[0\].fillId=3/);
    });
});
