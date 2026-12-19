import { readFileSync } from 'node:fs';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, expectTypeOf, it, vi } from 'vitest';

import { OFFICE_REL_NS, SPREADSHEET_NS, X14 } from '../../../src/common/namespace.js';
import {
    type CfRule,
    type ConditionalFormatting,
    type FConditionalFormatting,
    type FConditionalFormattingRule,
    FRange,
    type X14CfRule,
    type X14ConditionalFormatting,
    openWorkbook,
} from '../../../src/index.js';

const uid = '{ABCDEF01-2222-3333-4444-555555555555}';

const theme = unzipSync(
    readFileSync(new URL('../../fixtures/synthetic/styles/theme-version.xlsx', import.meta.url)),
)['xl/theme/theme1.xml'];

function worksheet(content = '', styles?: string) {
    if (!theme) throw new Error('缺少主题');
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
            `<Relationships xmlns="${rel}"><Relationship Id="r1" Type="${OFFICE_REL_NS}/worksheet" Target="sheet.xml"/>
            <Relationship Id="r2" Type="${OFFICE_REL_NS}/theme" Target="theme/theme1.xml"/>
            ${styles === undefined ? '' : `<Relationship Id="r3" Type="${OFFICE_REL_NS}/styles" Target="styles.xml"/>`}
            </Relationships>`,
        ),
        'xl/theme/theme1.xml': theme,
        ...(styles === undefined
            ? {}
            : {
                  'xl/styles.xml': strToU8(
                      `<styleSheet xmlns="${SPREADSHEET_NS}">${styles}</styleSheet>`,
                  ),
              }),
        'xl/sheet.xml': strToU8(`<worksheet xmlns="${SPREADSHEET_NS}" xmlns:x14="${X14}"
            xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
            <sheetData/>${content}</worksheet>`),
    });
    const wb = openWorkbook(bytes);
    const ws = wb.worksheetAt(0);
    if (!ws) throw new Error('缺少工作表');
    return { wb, ws };
}

function extension(rules: string, sqref = 'B2') {
    return `<ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>
        <x14:conditionalFormatting>${rules}<xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>
    </x14:conditionalFormattings></ext>`;
}

const numFmt = '<numFmt numFmtId="176" formatCode="0.0000"/>';
const inline = `<extLst>${extension(`<x14:cfRule priority="2" type="expression" id="${uid}">
    <xm:f>Other!A1</xm:f><x14:dxf><font><color rgb="FFABCDEF"/></font>${numFmt}
    <fill><patternFill><fgColor theme="4"/><bgColor indexed="2"/></patternFill></fill>
    <border><left><color indexed="66"/></left><right><color theme="12"/></right></border>
    </x14:dxf></x14:cfRule>`)}</extLst>`;

describe('条件格式门面', () => {
    it.each([
        { sqref: 'A$1:A$1048576', refs: ['A1:A1048576'], last: 'A1048576' },
        { sqref: '$A$1:$B$5 C$2:$D$4', refs: ['A1:B5', 'C2:D4'], last: 'D4' },
        { sqref: 'A1:B5 C2:D4', refs: ['A1:B5', 'C2:D4'], last: 'D4' },
    ])('保留区域原文 $sqref 并按规范化坐标反查', ({ sqref, refs, last }) => {
        const { wb, ws } = worksheet(
            `<conditionalFormatting sqref="${sqref}"><cfRule priority="1" type="expression"><formula>1</formula></cfRule></conditionalFormatting>`,
        );
        const [block] = ws.conditionalFormattings();
        expect(block?.sqref).toBe(sqref);
        expect(block?.ranges.map((r) => r.ref)).toEqual(refs);
        expect(block?.rules[0]?.type).toBe('expression');
        expect(ws.cell('A1').conditionalFormattings()).toEqual([block]);
        expect(ws.cell(last).conditionalFormattings()).toEqual([block]);
        expect(ws.cell('C1').conditionalFormattings()).toEqual([]);
        expect(wb.diagnostics()).toHaveLength(sqref.includes('$') ? 1 : 0);
    });

    it('缓存空列表', () => {
        const { ws } = worksheet();
        expect(ws.conditionalFormattings()).toEqual([]);
        expect(ws.conditionalFormattings()).toBe(ws.conditionalFormattings());
        expect(ws.cell('B2').conditionalFormattings()).toEqual([]);
    });

    it('按声明顺序反查重叠区域，省略区域的块只在表级可见', () => {
        const { ws } = worksheet(`<conditionalFormatting sqref="B2:C4 A1:B2">
            <cfRule priority="2" type="cellIs" operator="between"><formula>2</formula><formula>4</formula></cfRule>
            </conditionalFormatting><conditionalFormatting pivot="1">
            <cfRule priority="1" aboveAverage="0" stopIfTrue="1" percent="1" bottom="1" equalAverage="1" rank="3" stdDev="2"/>
            </conditionalFormatting>`);
        const [a, b] = ws.conditionalFormattings();
        expect(a?.partModel).toBe(ws.parts.worksheet.conditionalFormattings[0]);
        expect(a?.ranges.map((r) => r.ref)).toEqual(['B2:C4', 'A1:B2']);
        expect(a?.ranges[0]).toBeInstanceOf(FRange);
        expect(a?.pivot).toBe(false);
        expect(a?.partModel.pivot).toBeUndefined();
        expect(a?.rules[0]).toMatchObject({
            priority: 2,
            type: 'cellIs',
            operator: 'between',
            formulas: ['2', '4'],
            stopIfTrue: false,
            aboveAverage: true,
            percent: false,
            bottom: false,
            equalAverage: false,
            partModel: { aboveAverage: undefined, stopIfTrue: undefined },
        });
        expect(b).toMatchObject({
            pivot: true,
            sqref: undefined,
            ranges: [],
            rules: [
                {
                    aboveAverage: false,
                    stopIfTrue: true,
                    percent: true,
                    bottom: true,
                    equalAverage: true,
                    rank: 3,
                    stdDev: 2,
                },
            ],
        });
        const cell = ws.cell('B2');
        expect(cell.exists).toBe(false);
        expect(cell.conditionalFormattings()).toHaveLength(1);
        expect(cell.conditionalFormattings()[0]).toBe(a);
        expect(ws.cell('D5').conditionalFormattings()).toEqual([]);
        expect(ws.usedRange()).toBeUndefined();
        expect([...ws.iterCells()]).toEqual([]);
    });

    it('同一 dxfId 共享差量格式，内联数字格式不查重复编号', () => {
        const { ws } = worksheet(
            `<conditionalFormatting sqref="A1"><cfRule priority="1" dxfId="0"/><cfRule priority="2" dxfId="0"/></conditionalFormatting>`,
            `<numFmts>${numFmt}${numFmt}</numFmts><dxfs><dxf>
            <font><b/><color theme="4" tint="0.4"/></font>${numFmt}
            <fill><patternFill patternType="solid"/></fill><alignment horizontal="center"/>
            <border><bottom style="thin"/></border><protection locked="0"/></dxf></dxfs>`,
        );
        const rules = ws.conditionalFormattings()[0]?.rules;
        const style = rules?.[0]?.style();
        expect(style).toBe(rules?.[0]?.style());
        expect(style).toBe(rules?.[1]?.style());
        expect(style?.font?.color?.rgb).toBe('B974D5');
        expect(style?.font?.bold).toBe(true);
        expect(style?.fill?.patternType).toBe('solid');
        expect(style?.border?.bottom?.hasLine).toBe(true);
        expect(style?.alignment?.horizontal).toBe('center');
        expect(style?.protection?.locked).toBe(false);
        expect(style?.numFmt).toMatchObject({ id: 176, formatCode: '0.0000' });
        expect(style?.numFmt).toBe(style?.numFmt);
        expect(style?.numFmt?.partModel).toBe(style?.partModel.numFmt);
    });

    it.each([undefined, '<dxfs><dxf/></dxfs>'])('仅在解析悬空引用时查询样式表（%s）', (styles) => {
        const { ws, wb } = worksheet(
            '<conditionalFormatting sqref="B2"><cfRule priority="1"/><cfRule priority="2" dxfId="1"/></conditionalFormatting>',
            styles,
        );
        const load = vi.spyOn(wb.parts, 'styles');
        const block = ws.conditionalFormattings()[0];
        expect(ws.cell('B2').conditionalFormattings()[0]).toBe(block);
        expect(block?.rules[0]?.style()).toBeUndefined();
        expect(load).not.toHaveBeenCalled();
        expect(() => block?.rules[1]?.style()).toThrowError(
            expect.objectContaining({ code: 'INVALID_STYLES', path: ws.path }),
        );
    });

    it.each([
        [uid.toLowerCase(), uid.toLowerCase()],
        [uid.toLowerCase(), uid],
        [uid, uid.toLowerCase()],
    ])(
        '按 GUID 忽略大小写配对首条补充规则，混合块只列独立规则，孤立声明保留在原始扩展 %#',
        (standardId, extensionId) => {
            const standard = `<conditionalFormatting sqref="B2"><cfRule priority="1" type="dataBar">
            <dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>
            <extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${standardId}</x14:id></ext></extLst>
            </cfRule></conditionalFormatting>`;
            function bar(attrs: string, fill = '') {
                return `<x14:cfRule type="dataBar" ${attrs}><x14:dataBar negativeBarColorSameAsPositive="1" axisPosition="none">
            <x14:cfvo type="min"/><x14:cfvo type="max"/>${fill}</x14:dataBar></x14:cfRule>`;
            }
            const paired = bar(`id="${extensionId}"`, '<x14:fillColor rgb="FF638EC6"/>');
            const { ws } = worksheet(`${standard}<extLst>
            ${extension(paired + bar('') + bar('id="{11111111-2222-3333-4444-555555555555}"'))}
            ${extension(paired + bar('priority="3"', '<x14:fillColor theme="4"/>'))}
            ${extension('<x14:cfRule priority="2" type="expression"><xm:f>A1</xm:f></x14:cfRule>')}
            </extLst>`);
            const ext = ws.parts.worksheet.extLst[0];
            if (ext?.type !== 'conditionalFormattings') throw new Error('缺少扩展');
            const raw = ext.conditionalFormattings[0]?.cfRules;
            expect(raw).toHaveLength(3);
            expect(raw?.[0]?.id).toBe(extensionId);
            const blocks = ws.conditionalFormattings();
            expectTypeOf(blocks).toEqualTypeOf<readonly FConditionalFormatting[]>();
            expect(blocks.map((b) => b.source)).toEqual(['standard', 'x14', 'x14']);
            expect(blocks.map((b) => b.rules.map((r) => r.priority))).toEqual([[1], [3], [2]]);
            expect(ws.cell('B2').conditionalFormattings()[1]).toBe(blocks[1]);
            for (const block of blocks) {
                if (block.source === 'standard')
                    expectTypeOf(block.partModel).toEqualTypeOf<ConditionalFormatting>();
                else expectTypeOf(block.partModel).toEqualTypeOf<X14ConditionalFormatting>();
                expectTypeOf(block.rules).toEqualTypeOf<readonly FConditionalFormattingRule[]>();
                for (const rule of block.rules) {
                    if (rule.source === 'standard') {
                        expectTypeOf(rule.partModel).toEqualTypeOf<CfRule>();
                        expect(rule.x14Extension).toBe(raw?.[0]);
                        expect(rule.x14Extension?.dataBar?.fillColor?.rgb).toBe('FF638EC6');
                    } else {
                        expectTypeOf(rule.partModel).toEqualTypeOf<X14CfRule>();
                        expect(rule.style()).toBeUndefined();
                    }
                }
            }
            expect(blocks[1]?.rules[0]?.partModel.dataBar).toMatchObject({
                fillColor: { theme: 4 },
            });
        },
    );

    it('无样式表时解析内联颜色、主题、默认调色板和数字格式', () => {
        const { ws, wb } = worksheet(inline);
        expect(wb.parts.styles()).toBeUndefined();
        const rule = ws.conditionalFormattings()[0]?.rules[0];
        expect(rule).toMatchObject({
            source: 'x14',
            id: uid,
            formulas: ['Other!A1'],
            aboveAverage: true,
            stopIfTrue: false,
        });
        const style = rule?.style();
        expect(style).toBe(rule?.style());
        expect(style?.font?.color?.rgb).toBe('ABCDEF');
        expect(style?.fill?.fgColor?.rgb).toBe('8030A0');
        expect(style?.fill?.bgColor?.rgb).toBe('FF0000');
        expect(style?.numFmt).toMatchObject({ id: 176, formatCode: '0.0000' });
        expect(style?.alignment).toBeUndefined();
        for (const side of [style?.border?.left, style?.border?.right]) {
            expect(() => side?.color?.rgb).toThrowError(
                expect.objectContaining({ code: 'INVALID_STYLES', path: ws.path }),
            );
        }
    });

    it('内联索引色优先读取自定义调色板，越界颜色报错指向声明所在工作表', () => {
        const { ws, wb } = worksheet(
            inline,
            '<colors><indexedColors><rgbColor rgb="FF000000"/><rgbColor rgb="FFFFFFFF"/><rgbColor rgb="FF123456"/></indexedColors></colors>',
        );
        const load = vi.spyOn(wb.parts, 'styles');
        const style = ws.conditionalFormattings()[0]?.rules[0]?.style();
        expect(() => style?.border?.right?.color?.rgb).toThrowError(
            expect.objectContaining({ code: 'INVALID_STYLES', path: ws.path }),
        );
        expect(load).not.toHaveBeenCalled();
        expect(style?.fill?.bgColor?.rgb).toBe('123456');
        expect(() => style?.border?.left?.color?.rgb).toThrowError(
            expect.objectContaining({ code: 'INVALID_STYLES', path: ws.path }),
        );
    });
});
