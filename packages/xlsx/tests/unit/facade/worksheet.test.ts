import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OFFICE_REL_NS, SPREADSHEET_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { FCell, FCol, FRange, FRow, openWorkbook } from '../../../src/index.js';
import { PERSON_REL_TYPE } from '../../../src/parts/persons/index.js';
import { THREADED_COMMENT_REL_TYPE } from '../../../src/parts/threaded-comments/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';

const P1 = '{11111111-1111-1111-1111-111111111111}';
const P2 = '{22222222-2222-2222-2222-222222222222}';
const C1 = '{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}';
const C2 = '{BBBBBBBB-BBBB-BBBB-BBBB-BBBBBBBBBBBB}';
const M1 = '{CCCCCCCC-CCCC-CCCC-CCCC-CCCCCCCCCCCC}';

function zipFiles(files: Record<string, string>): Uint8Array {
    const entries: Record<string, Uint8Array> = {};
    for (const [k, v] of Object.entries(files)) {
        entries[k] = strToU8(v);
    }
    return zipSync(entries);
}

function expectErrorCode(fn: () => void, code: string): void {
    try {
        fn();
        expect.unreachable(`expected XlsxError(${code})`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}

describe('facade/worksheet (FWorksheet, FRange, FCell, and cross-part entity lookups)', () => {
    it('supports dimension vs usedRange, FRange matrix/iterators, FCell lookups on existing & missing cells, and cross-part dereferencing', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheets>
                    <sheet name="Main" sheetId="1" r:id="rId1"/>
                    <sheet name="Empty" sheetId="2" r:id="rId2"/>
                </sheets>
            </workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>
                <Relationship Id="rId3" Type="${OFFICE_REL_NS}/sharedStrings" Target="sharedStrings.xml"/>
                <Relationship Id="rId4" Type="${PERSON_REL_TYPE}" Target="persons/person.xml"/>
            </Relationships>`,
            'xl/sharedStrings.xml': `<sst xmlns="${SPREADSHEET_NS}">
                <si><r><rPr><b/></rPr><t>Title</t></r><r><t> 1</t></r></si>
                <si><t>Alice</t></si>
            </sst>`,
            'xl/persons/person.xml': `<personList xmlns="${TC_NS}">
                <person displayName="Alice" id="${P1}" userId="alice@example.com"/>
                <person displayName="Bob" id="${P2}" userId="bob@example.com"/>
            </personList>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <dimension ref="a1:Z99"/>
                <cols><col min="1" max="2" width="20" customWidth="1"/></cols>
                <sheetData>
                    <row r="1">
                        <c r="A1" t="s"><v>0</v></c>
                        <c r="B1" t="inlineStr"><is><r><rPr><i/></rPr><t>Inline</t></r></is></c>
                    </row>
                    <row r="2">
                        <c r="A2" t="s"><v>1</v></c>
                        <c r="B2"><f>10+20</f><v>30</v></c>
                    </row>
                </sheetData>
                <mergeCells count="1"><mergeCell ref="c1:d2"/></mergeCells>
                <conditionalFormatting sqref="B2:C3">
                    <cfRule type="cellIs" operator="greaterThan" priority="1"><formula>10</formula></cfRule>
                </conditionalFormatting>
                <dataValidations count="1">
                    <dataValidation type="whole" sqref="B2:B5 C2"><formula1>0</formula1><formula2>100</formula2></dataValidation>
                </dataValidations>
                <hyperlinks>
                    <hyperlink ref="a1:b1" r:id="rIdLink1" tooltip="Open Site"/>
                    <hyperlink ref="C2" location="Empty!A1" display="Jump"/>
                </hyperlinks>
                <tableParts count="1"><tablePart r:id="rIdTable1"/></tableParts>
            </worksheet>`,
            'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rIdLink1" Type="${OFFICE_REL_NS}/hyperlink" Target="https://example.com/report" TargetMode="External"/>
                <Relationship Id="rIdTable1" Type="${OFFICE_REL_NS}/table" Target="../tables/table1.xml"/>
                <Relationship Id="rIdComments" Type="${OFFICE_REL_NS}/comments" Target="../comments1.xml"/>
                <Relationship Id="rIdTC" Type="${THREADED_COMMENT_REL_TYPE}" Target="../threadedComments/threadedComment1.xml"/>
            </Relationships>`,
            'xl/tables/table1.xml': `<table xmlns="${SPREADSHEET_NS}" id="1" name="Sales" displayName="SalesTable" ref="a1:b2">
                <tableColumns count="2"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Score"/></tableColumns>
            </table>`,
            'xl/comments1.xml': `<comments xmlns="${SPREADSHEET_NS}">
                <authors><author>Reviewer</author></authors>
                <commentList>
                    <comment ref="c2" authorId="0"><text xml:space="preserve"><r><t>Check </t></r><r><t xml:space="default"> C2 </t></r></text></comment>
                    <comment ref="C2" authorId="0"><text><t>Second</t></text></comment>
                </commentList>
            </comments>`,
            'xl/threadedComments/threadedComment1.xml': `<ThreadedComments xmlns="${TC_NS}">
                <threadedComment ref="C2" dT="2026-06-15T10:00:00Z" personId="${P1}" id="${C1}">
                    <text>Ping @Bob</text>
                    <mentions><mention mentionpersonId="${P2}" mentionId="${M1}" startIndex="5" length="4"/></mentions>
                </threadedComment>
                <threadedComment dT="2026-06-15T10:05:00Z" personId="${P2}" id="${C2}" parentId="${C1}">
                    <text>On it</text>
                </threadedComment>
            </ThreadedComments>`,
            'xl/worksheets/sheet2.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
        });

        const wb = openWorkbook(bytes);
        const ws = wb.worksheet('main');
        const emptyWs = wb.worksheet('empty');
        expect(ws).toBeDefined();
        expect(emptyWs).toBeDefined();
        if (!ws || !emptyWs) {
            return;
        }

        // dimension vs usedRange (declared A1:Z99 vs actual populated A1:B2; empty sheet has undefined for both)
        expect(ws.parts.worksheet.dimension).toEqual({ ref: 'a1:Z99' });
        expect(ws.parts.worksheet.mergeCells).toEqual([{ ref: 'c1:d2' }]);
        expect(ws.dimension()?.ref).toBe('A1:Z99');
        expect(ws.usedRange()?.ref).toBe('A1:B2');
        expect(emptyWs.dimension()).toBeUndefined();
        expect(emptyWs.usedRange()).toBeUndefined();

        // FCell on existing cells
        const a1 = ws.cell('a1');
        expect(a1).toBeInstanceOf(FCell);
        expect(a1.ref).toBe('A1');
        expect(a1.row).toBe(1);
        expect(a1.col).toBe(1);
        expect(a1.exists).toBe(true);
        expect(a1.value).toBe('Title1');
        expect(a1.valueType).toBe('string');
        expect(a1.formula()).toBeUndefined();
        expect(a1.richText?.r).toHaveLength(2);
        expect(a1.richText?.r[1]?.t).toBe(' 1');
        expect(a1.partModel?.t).toBe('s');

        const b1 = ws.cell(1, 2);
        expect(b1.value).toBe('Inline');
        expect(b1.richText?.r[0]).toMatchObject({ t: 'Inline', rPr: { i: true } });

        const b2 = ws.cell('B2');
        expect(b2.value).toBe(30);
        expect(b2.valueType).toBe('number');
        expect(b2.formula()).toMatchObject({
            type: 'normal',
            text: '10+20',
            isMaster: true,
            masterRef: 'B2',
            isDynamic: false,
        });
        expect(b2.richText).toBeUndefined();
        expect(b2.table()?.ref).toBe('a1:b2');
        expect(b2.table()?.displayName).toBe('SalesTable');
        expect(b2.dataValidations()).toMatchObject([{ source: 'standard', operator: 'between' }]);
        expect(b2.dataValidations()[0]?.partModel).toBe(
            ws.parts.worksheet.dataValidations?.dataValidations[0],
        );
        const block = ws.conditionalFormattings()[0];
        expect(b2.conditionalFormattings()).toMatchObject([
            { source: 'standard', sqref: 'B2:C3', rules: [{ type: 'cellIs', formulas: ['10'] }] },
        ]);
        expect(b2.conditionalFormattings()[0]).toBe(block);

        // FCell on missing XML cell (C2 does NOT exist in <sheetData>, yet reverse lookups all work and do NOT pollute usedRange/iterCells!)
        const c2 = ws.cell('C2');
        expect(c2.exists).toBe(false);
        expect(c2.partModel).toBeUndefined();
        expect(c2.value).toBeNull();
        expect(c2.valueType).toBe('empty');
        expect(c2.formula()).toBeUndefined();
        expect(c2.richText).toBeUndefined();
        expect(c2.mergedRange()?.ref).toBe('C1:D2');
        expect(c2.hyperlink()).toMatchObject({
            ref: 'C2',
            target: undefined,
            location: 'Empty!A1',
            display: 'Jump',
        });
        expect(c2.comment()?.partModel.ref).toBe('c2');
        expect(c2.comment()).toMatchObject({
            ref: 'C2',
            author: 'Reviewer',
            text: 'Check C2',
        });
        expect(c2.threadedComments()).toHaveLength(2);
        expect(c2.threadedComments()[0]).toMatchObject({
            id: C1,
            createdAt: '2026-06-15T10:00:00Z',
            author: { displayName: 'Alice' },
            text: 'Ping @Bob',
            mentions: [{ person: { displayName: 'Bob' }, startIndex: 5, length: 4 }],
        });
        expect(c2.threadedComments()[1]?.author?.displayName).toBe('Bob');
        // Reply without explicit ref still resolves via parentId while keeping ref === undefined faithfully
        expect(c2.threadedComments()[1]?.ref).toBeUndefined();
        expect(c2.threadedComments()[1]?.partModel.ref).toBeUndefined();
        expect(c2.dataValidations()[0]).toBe(ws.dataValidations()[0]);
        expect(c2.conditionalFormattings()).toHaveLength(1);
        expect(c2.conditionalFormattings()[0]).toBe(block);
        expect(ws.usedRange()?.ref).toBe('A1:B2');

        // External hyperlink covering multi-cell range A1:B1
        expect(b1.hyperlink()?.partModel.ref).toBe('a1:b1');
        expect(b1.hyperlink()).toMatchObject({
            ref: 'A1:B1',
            target: 'https://example.com/report',
            tooltip: 'Open Site',
        });
        expect(ws.hyperlinks()).toHaveLength(2);
        expect(ws.comments().map((item) => item.partModel.ref)).toEqual(['c2', 'C2']);
        expect(c2.comment()).toBe(ws.comments()[0]);
        expect(ws.threadedComments()).toHaveLength(2);
        expect(ws.tables()).toHaveLength(1);
        expect(ws.table('salestable')?.name).toBe('Sales');
        expect(ws.table('SALES')?.displayName).toBe('SalesTable');
        expect(ws.table('missing')).toBeUndefined();

        const row = ws.row(1);
        expect(row).toBeInstanceOf(FRow);
        expect(row.worksheet).toBe(ws);
        expect(row.partModel).toBe(ws.parts.worksheet.rows.get(1));
        expect(row).toMatchObject({ row: 1, exists: true });
        expect(ws.row(99)).toMatchObject({
            row: 99,
            exists: false,
            partModel: undefined,
            height: undefined,
            hidden: undefined,
        });
        expect(ws.parts.worksheet.rows.has(99)).toBe(false);

        const col = ws.col('b');
        expect(col).toBeInstanceOf(FCol);
        expect(col.worksheet).toBe(ws);
        expect(col).toMatchObject({ col: 2, exists: true, width: 20, hidden: undefined });
        expect(col.partModel).toBe(ws.col(1).partModel);
        expect(ws.col(1).col).toBe(1);
        expect(ws.col('AA')).toMatchObject({
            col: 27,
            exists: false,
            partModel: undefined,
            width: undefined,
            hidden: undefined,
        });
        expect(ws.parts.worksheet.cols).toHaveLength(1);
        expect(ws.usedRange()?.ref).toBe('A1:B2');

        // FRange dense matrix, iterRows, iterCols, contains, and huge sparse iterCells
        const r = ws.range('a1:c2');
        expect(r).toBeInstanceOf(FRange);
        expect(r.ref).toBe('A1:C2');
        expect(r.rowCount).toBe(2);
        expect(r.colCount).toBe(3);
        expect(r.values()).toEqual([
            ['Title1', 'Inline', null],
            ['Alice', 30, null],
        ]);
        expect(r.cells().map((row) => row.map((c) => [c.ref, c.exists]))).toEqual([
            [
                ['A1', true],
                ['B1', true],
                ['C1', false],
            ],
            [
                ['A2', true],
                ['B2', true],
                ['C2', false],
            ],
        ]);
        expect([...r.iterCells()].map((c) => c.ref)).toEqual(['A1', 'B1', 'A2', 'B2']);
        expect([...r.iterRows()].map((row) => row.map((c) => c.ref))).toEqual([
            ['A1', 'B1', 'C1'],
            ['A2', 'B2', 'C2'],
        ]);
        expect([...r.iterCols()].map((col) => col.map((c) => c.ref))).toEqual([
            ['A1', 'A2'],
            ['B1', 'B2'],
            ['C1', 'C2'],
        ]);
        expect(r.contains('B2')).toBe(true);
        expect(r.contains(2, 3)).toBe(true);
        expect(r.contains('D2')).toBe(false);
        expect(r.contains(3, 1)).toBe(false);

        // Single-cell range normalization for both string and numeric overloads
        expect(ws.range('b2:b2').ref).toBe('B2');
        expect(ws.range(2, 2, 2, 2).ref).toBe('B2');

        // Huge range sparse iterCells is O(existing cells), never OOM
        const huge = ws.range('A1:XFD1048576');
        expect([...huge.iterCells()].map((c) => c.ref)).toEqual(['A1', 'B1', 'A2', 'B2']);
    });

    function openWorksheet(content: string) {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
            </workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
            </Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                ${content}
            </worksheet>`,
        });
        const ws = openWorkbook(bytes).worksheet('S1');
        if (!ws) throw new Error('缺少工作表');
        return ws;
    }

    it('单格冒号声明保留两个端点，查询返回单格', () => {
        const ws = openWorksheet('<dimension ref="c4:C4"/><sheetData/>');
        expect(ws.parts.worksheet.dimension?.ref).toBe('c4:C4');
        expect(ws.dimension()?.ref).toBe('C4');
    });

    it('区域查询允许各端点分别指定绝对行列，返回规范坐标并只遍历已有单元格', () => {
        const ws = openWorksheet(`<sheetData>
            <row r="1"><c r="A1"/><c r="D1"/></row>
            <row r="5"><c r="C5"/></row>
            <row r="6"><c r="A6"/></row>
        </sheetData>`);
        for (const ref of ['A1:C5', '$A$1:$C$5', '$A1:C$5', 'a$1:$c5']) {
            const range = ws.range(ref);
            expect(range).toMatchObject({
                ref: 'A1:C5',
                startRow: 1,
                startCol: 1,
                endRow: 5,
                endCol: 3,
            });
            expect([...range.iterCells()].map((cell) => cell.ref)).toEqual(['A1', 'C5']);
        }
        expect(ws.range('$A$1').ref).toBe('A1');
        expect(ws.range('$aa2:AA$2').ref).toBe('AA2');
        expect(ws.range('$xfd$1048576').ref).toBe('XFD1048576');
        expect(ws.range(1, 1, 1_048_576, 16_384).ref).toBe('A1:XFD1048576');
    });

    it.each([
        { sqref: 'A$1:A$1048576', count: 1 },
        { sqref: 'A1:A1048576', count: 0 },
    ])('按条件格式原文 $sqref 稀疏查询，保留声明与诊断', ({ sqref, count }) => {
        const ws = openWorksheet(`
            <sheetData>
                <row r="3"><c r="A3"/><c r="B3"/></row>
                <row r="4"><c r="A4"/></row>
                <row r="5"><c r="A5"/></row>
            </sheetData>
            <conditionalFormatting sqref="${sqref}"><cfRule priority="1"/></conditionalFormatting>
        `);
        const part = ws.parts.worksheet;
        const ref = part.conditionalFormattings[0]?.sqref;
        if (!ref) throw new Error('缺少条件格式区域');
        const diagnostics = structuredClone(part.diagnostics);
        expect(diagnostics).toHaveLength(count);
        const range = ws.range(ref);
        expect(range.ref).toBe('A1:A1048576');
        expect([...range.iterCells()].map((cell) => cell.ref)).toEqual(['A3', 'A4', 'A5']);
        expect(part.conditionalFormattings[0]?.sqref).toBe(sqref);
        expect(part.diagnostics).toEqual(diagnostics);
    });

    it.each([
        ['1:5', 'A1:XFD5'],
        ['B:D', 'B1:D1048576'],
        ['1048576:1048576', 'A1048576:XFD1048576'],
        ['XFD:XFD', 'XFD1:XFD1048576'],
    ])('dimension 保留 %s 并独立解释声明和实际范围', (ref, expanded) => {
        const ws = openWorksheet(`<dimension ref="${ref}"/><sheetData>
            <row r="2"><c r="B2"><v>10</v></c></row></sheetData>`);
        expect(ws.parts.worksheet.dimension).toEqual({ ref });
        expect(ws.dimension()?.ref).toBe(expanded);
        expect(ws.usedRange()?.ref).toBe('B2');
        expectErrorCode(() => ws.range(ref), 'INVALID_CELL_REF');
        expect(ws.parts.worksheet.diagnostics).toMatchObject([
            { code: 'INVALID_VALUE', element: 'dimension', attribute: 'ref', rawValue: ref },
        ]);
    });

    it.each([
        '???',
        'hello',
        '1_1',
        'A1:B',
        '1:A5',
        '0:5',
        '1:1048577',
        'A:XFE',
        '5:1',
        'D:B',
        '$1:$5',
        '$B:$D',
        '$A$1:$B$2',
        'B2:A1',
    ])('加载工作表时拒绝 dimension 声明 %s', (ref) => {
        expect(() => openWorksheet(`<dimension ref="${ref}"/><sheetData/>`)).toThrow(
            expect.objectContaining({ code: 'INVALID_CELL_REF', cellRef: ref }),
        );
    });

    it('标准条件格式和数据验证按原顺序解释混合列表，保留重复项并支持反查', () => {
        const sqref = 'B2:B3 G:G 5:6 $K$8 G:G';
        const ws = openWorksheet(`<sheetData/>
            <conditionalFormatting sqref="${sqref}"><cfRule priority="1"/></conditionalFormatting>
            <dataValidations><dataValidation sqref="${sqref}"/></dataValidations>`);
        const cf = ws.conditionalFormattings()[0];
        const dv = ws.dataValidations()[0];
        for (const group of [cf, dv]) {
            expect(group?.sqref).toBe(sqref);
            expect(group?.ranges.map((range) => range.ref)).toEqual([
                'B2:B3',
                'G1:G1048576',
                'A5:XFD6',
                'K8',
                'G1:G1048576',
            ]);
        }
        for (const ref of ['G1048576', 'XFD6', 'K8']) {
            expect(ws.cell(ref).conditionalFormattings()).toEqual([cf]);
            expect(ws.cell(ref).dataValidations()).toEqual([dv]);
        }
        expect(ws.cell('H8').conditionalFormattings()).toEqual([]);
        expect(ws.cell('H8').dataValidations()).toEqual([]);
        expect(ws.parts.worksheet.diagnostics).toMatchObject(
            ['conditionalFormatting', 'dataValidation'].map((element) => ({
                code: 'INVALID_VALUE',
                element,
                attribute: 'sqref',
                rawValue: sqref,
            })),
        );
    });

    it.each([
        ['1:1', 'A1:XFD1', 'XFD1'],
        ['$A$1:$C$1', 'A1:C1', 'C1'],
    ])('合并区域 %s 保留声明并支持从属格反查', (ref, expanded, member) => {
        const ws = openWorksheet(`<sheetData/><mergeCells><mergeCell ref="${ref}"/></mergeCells>`);
        expect(ws.parts.worksheet.mergeCells[0]?.ref).toBe(ref);
        expect(ws.mergedRanges()[0]?.ref).toBe(expanded);
        expect(ws.cell(member).mergedRange()).toBe(ws.mergedRanges()[0]);
        expect(ws.parts.worksheet.diagnostics).toMatchObject([
            { code: 'INVALID_VALUE', element: 'mergeCell', attribute: 'ref', rawValue: ref },
        ]);
    });

    it.each([
        ['B:B', 'B1048576'],
        ['2:2', 'XFD2'],
        ['$B$2', 'B2'],
    ])('超链接 %s 支持边界反查', (ref, member) => {
        const ws = openWorksheet(
            `<sheetData/><hyperlinks><hyperlink ref="${ref}" location="S1!A1"/></hyperlinks>`,
        );
        expect(ws.cell(member).hyperlink()?.partModel.ref).toBe(ref);
        expect(ws.cell('A1').hyperlink()).toBeUndefined();
        expect(ws.parts.worksheet.diagnostics).toMatchObject([
            { code: 'INVALID_VALUE', element: 'hyperlink', attribute: 'ref', rawValue: ref },
        ]);
    });

    it('文件声明的显式坐标与调用方区域查询分别校验', () => {
        const ws = openWorksheet(
            '<dimension ref="xfe1"/><sheetData/><mergeCells><mergeCell ref="A1:A1048577"/></mergeCells>',
        );
        expect(ws.dimension()?.ref).toBe('XFE1');
        expect(ws.mergedRanges()[0]?.ref).toBe('A1:A1048577');
        expect(ws.cell('A1').mergedRange()).toBe(ws.mergedRanges()[0]);
        expectErrorCode(() => ws.range('XFE1'), 'INVALID_CELL_REF');
    });

    it('区域查询拒绝错位标记、非法端点、倒置、越界及非单一区域，并保留报错原文', () => {
        const ws = openWorksheet('<sheetData/>');
        for (const ref of [
            '$$A1',
            'A$$1',
            'A1$',
            'A$0',
            'A$01',
            'A1:$B$$2',
            'A$1:B2$',
            '$A$1:',
            '$C1:B$2',
            'A$3:$B2',
            '$A1:B2:C3',
            '$XFE$1',
            'A1:A$1048577',
            'XFE1',
            'A1048577',
            'S1!$A$1',
            'SalesTotal',
            '$A:$B',
            '$1:$2',
            '$A1 B2',
            '$A1,B2',
        ]) {
            expect(() => ws.range(ref), ref).toThrowError(
                expect.objectContaining({ code: 'INVALID_CELL_REF', path: ws.path, cellRef: ref }),
            );
        }
        expectErrorCode(() => ws.range(1, 1, 1_048_577, 1), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.range(1, 1, 1, 16_385), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.cell('$A$1'), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.range('A1').contains('$A$1'), 'INVALID_CELL_REF');
    });

    it('fails fast with INVALID_CELL_REF on invalid coordinates, ranges, rows, cols, and broken hyperlink rels', () => {
        const ws = openWorksheet(`
            <sheetData><row r="1"><c r="A1" t="s"><v>99</v></c></row></sheetData>
            <hyperlinks><hyperlink ref="a1:b1" r:id="rIdMissing"/></hyperlinks>
        `);

        expectErrorCode(() => ws.cell('bad'), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.cell('A0'), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.cell(0, 1), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.cell(1, 0), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.cell(1.5, 1), 'INVALID_CELL_REF');

        expectErrorCode(() => ws.range('C3:A1'), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.range('A1:B2:C3'), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.range(3, 1, 1, 1), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.range(1, 3, 1, 1), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.range(0, 1, 1, 1), 'INVALID_CELL_REF');

        expectErrorCode(() => ws.row(0), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.row(-1), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.row(1.2), 'INVALID_CELL_REF');

        expectErrorCode(() => ws.col(0), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.col(''), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.col('A1'), 'INVALID_CELL_REF');
        expectErrorCode(() => ws.col('1'), 'INVALID_CELL_REF');

        const r = ws.range('A1:B2');
        expectErrorCode(() => r.contains('bad'), 'INVALID_CELL_REF');
        expectErrorCode(() => r.contains(0, 1), 'INVALID_CELL_REF');

        // Out-of-bounds shared string index throws INVALID_SHARED_STRING_INDEX on both value and richText
        expectErrorCode(() => void ws.cell('A1').value, 'INVALID_SHARED_STRING_INDEX');
        expectErrorCode(() => void ws.cell('A1').richText, 'INVALID_SHARED_STRING_INDEX');

        // Broken hyperlink r:id throws INVALID_WORKSHEET
        expect(() => ws.hyperlinks()).toThrow(
            expect.objectContaining({ code: 'INVALID_WORKSHEET', cellRef: 'a1:b1' }),
        );
    });

    it('按规范化 OPC 路径在工作簿内跨页签复用表格、透视表、切片器与批注 Part 实例', () => {
        const X14_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
        const SLICER_REL = 'http://schemas.microsoft.com/office/2007/relationships/slicer';
        const sheetXml = `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:x14="${X14_NS}">
            <sheetData/>
            <tableParts count="1"><tablePart r:id="rIdTable"/></tableParts>
            <extLst>
                <ext uri="{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}">
                    <x14:slicerList><x14:slicer r:id="rIdSlicer"/></x14:slicerList>
                </ext>
            </extLst>
        </worksheet>`;
        const sheetRels = `<Relationships xmlns="${REL_NS}">
            <Relationship Id="rIdTable" Type="${OFFICE_REL_NS}/table" Target="../tables/table1.xml"/>
            <Relationship Id="rIdPivot" Type="${OFFICE_REL_NS}/pivotTable" Target="../pivotTables/pivotTable1.xml"/>
            <Relationship Id="rIdSlicer" Type="${SLICER_REL}" Target="../slicers/slicer1.xml"/>
            <Relationship Id="rIdComments" Type="${OFFICE_REL_NS}/comments" Target="../comments1.xml"/>
            <Relationship Id="rIdTC" Type="${THREADED_COMMENT_REL_TYPE}" Target="../threadedComments/threadedComment1.xml"/>
        </Relationships>`;
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheets>
                    <sheet name="First" sheetId="1" r:id="rId1"/>
                    <sheet name="Second" sheetId="2" r:id="rId2"/>
                </sheets>
            </workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>
            </Relationships>`,
            'xl/worksheets/sheet1.xml': sheetXml,
            'xl/worksheets/sheet2.xml': sheetXml,
            'xl/worksheets/_rels/sheet1.xml.rels': sheetRels,
            'xl/worksheets/_rels/sheet2.xml.rels': sheetRels,
            'xl/tables/table1.xml': `<table xmlns="${SPREADSHEET_NS}" id="1" name="T1" displayName="T1" ref="A1:A2">
                <tableColumns count="1"><tableColumn id="1" name="Col1"/></tableColumns>
            </table>`,
            'xl/pivotTables/pivotTable1.xml': `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="PT1" cacheId="0" dataCaption="Values">
                <location ref="A1:B2" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/>
            </pivotTableDefinition>`,
            'xl/slicers/slicer1.xml': `<slicers xmlns="${X14_NS}">
                <slicer name="Region" cache="Slicer_Region" rowHeight="200000"/>
            </slicers>`,
            'xl/comments1.xml': `<comments xmlns="${SPREADSHEET_NS}">
                <authors><author>A</author></authors>
                <commentList><comment ref="A1" authorId="0"><text><t>Hi</t></text></comment></commentList>
            </comments>`,
            'xl/threadedComments/threadedComment1.xml': `<ThreadedComments xmlns="${TC_NS}">
                <threadedComment ref="A1" dT="2026-06-15T10:00:00Z" personId="${P1}" id="${C1}">
                    <text>Note</text>
                </threadedComment>
            </ThreadedComments>`,
        });

        const wb = openWorkbook(bytes);
        const first = wb.worksheet('First');
        const second = wb.worksheet('Second');
        if (!first || !second) throw new Error('missing worksheets');

        expect(first.parts.tables()[0]).toBe(second.parts.tables()[0]);
        expect(first.parts.pivotTables()[0]).toBe(second.parts.pivotTables()[0]);
        expect(first.parts.slicers()[0]).toBe(second.parts.slicers()[0]);
        expect(first.parts.comments()).toBe(second.parts.comments());
        expect(first.parts.threadedComments()).toBe(second.parts.threadedComments());
    });

    it('ws.col() 对交叠的 <col min max> 范围按文档顺序后写覆盖（last-wins）解析', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheets>
                    <sheet name="Overlap" sheetId="1" r:id="rId1"/>
                </sheets>
            </workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/styles" Target="styles.xml"/>
            </Relationships>`,
            'xl/styles.xml': `<styleSheet xmlns="${SPREADSHEET_NS}">
                <fonts count="2">
                    <font><name val="Calibri"/><sz val="11"/></font>
                    <font><b/><name val="Calibri"/><sz val="11"/></font>
                </fonts>
                <fills count="3">
                    <fill><patternFill patternType="none"/></fill>
                    <fill><patternFill patternType="gray125"/></fill>
                    <fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill>
                </fills>
                <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
                <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
                <cellXfs count="3">
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
                    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                </cellXfs>
            </styleSheet>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}">
                <cols>
                    <col min="1" max="3" width="15" style="1" customWidth="1" hidden="1"/>
                    <col min="2" max="2" width="30" customWidth="1"/>
                    <col min="3" max="4" width="25" style="2" hidden="0"/>
                </cols>
                <sheetData/>
            </worksheet>`,
        });

        const ws = openWorkbook(bytes).worksheet('Overlap');
        if (!ws) throw new Error('missing Overlap worksheet');
        const cols = ws.parts.worksheet.cols;

        // Col 1 (A): only covered by first <col>
        expect(ws.col(1)).toMatchObject({ col: 1, exists: true, width: 15, hidden: true });
        expect(ws.col(1).partModel).toBe(cols[0]);
        expect(ws.col(1).declaredStyle()?.index).toBe(1);
        expect(ws.col(1).declaredStyle()?.font?.bold).toBe(true);
        expect(ws.cell('A2').style()?.font?.bold).toBe(true);

        // Col 2 (B): overlapped by second <col> (width=30, style & hidden omitted -> cleared)
        expect(ws.col(2)).toMatchObject({ col: 2, exists: true, width: 30, hidden: undefined });
        expect(ws.col('B').partModel).toBe(cols[1]);
        expect(ws.col(2).declaredStyle()).toBeUndefined();
        expect(ws.cell('B2').style()?.index).toBe(0);
        expect(ws.cell('B2').style()?.font?.bold).toBeUndefined();

        // Col 3 (C): overlapped by third <col> (width=25, style=2, hidden=false)
        expect(ws.col(3)).toMatchObject({ col: 3, exists: true, width: 25, hidden: false });
        expect(ws.col('C').partModel).toBe(cols[2]);
        expect(ws.col(3).declaredStyle()?.index).toBe(2);
        expect(ws.cell('C2').style()?.index).toBe(2);

        // Col 4 (D): covered by third <col>
        expect(ws.col(4)).toMatchObject({ col: 4, exists: true, width: 25, hidden: false });
        expect(ws.col(4).partModel).toBe(cols[2]);
        expect(ws.col(4).declaredStyle()?.index).toBe(2);
    });
});
