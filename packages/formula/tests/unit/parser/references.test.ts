import { describe, expect, it } from 'vitest';

import { parseFormula } from '../../../src/parser/index.js';

describe('parser/references', () => {
    it('保留未加引号的 Unicode 单表、三维及外部引用', () => {
        for (const sheet of [
            '金额💰',
            'हिन्दी',
            'e\u0301cole',
            'AA·BB',
            'A—B',
            '①',
            '①A',
            '💰A',
            'A★B',
            'A±B',
            'A×B',
            'A“B',
            'A。B',
            'A＿B',
            'A\u2009B',
        ]) {
            expect(parseFormula(`${sheet}!A1`)).toMatchObject({
                type: 'ScopedRef',
                prefix: { sheet, quoted: false },
                prefixRange: { start: 0, end: sheet.length + 1 },
            });
        }
        for (const workbook of [undefined, '1']) {
            const book = workbook ? '[1]' : '';
            for (const [sheet, endSheet] of [
                ['金额💰', undefined],
                ['①', 'End_'],
                ['Start_', '金额💰'],
                ['①', '金额💰'],
            ] as const) {
                const prefix = `${book}${sheet}${endSheet ? `:${endSheet}` : ''}!`;
                expect(parseFormula(`${prefix}A1`)).toMatchObject({
                    type: 'ScopedRef',
                    prefix: { workbook, sheet, endSheet, quoted: false },
                    target: { range: { start: prefix.length, end: prefix.length + 2 } },
                });
            }
        }
    });

    it('classifies A1 cells, $ anchors, row/col ranges, and grid bounds per ECMA-376 §18.17.5.1', () => {
        expect(parseFormula('XFD1048576')).toEqual({
            type: 'CellRef',
            col: 16_384,
            row: 1_048_576,
            colAbs: false,
            rowAbs: false,
            raw: 'XFD1048576',
            range: { start: 0, end: 10 },
        });
        expect(parseFormula('$B$2')).toEqual({
            type: 'CellRef',
            col: 2,
            row: 2,
            colAbs: true,
            rowAbs: true,
            raw: '$B$2',
            range: { start: 0, end: 4 },
        });
        // 超出网格上限的无 `$` 标识符解析为 NameRef
        expect(parseFormula('XFE1')).toEqual({
            type: 'NameRef',
            name: 'XFE1',
            range: { start: 0, end: 4 },
        });
        // 自定义网格上限生效
        expect(parseFormula('C1', { maxCol: 2 })).toEqual({
            type: 'NameRef',
            name: 'C1',
            range: { start: 0, end: 2 },
        });
        expect(parseFormula('B1', { maxCol: 2 }).type).toBe('CellRef');

        // 整行与整列范围（含 `$` 与链式 `:`）
        expect(parseFormula('$1:3')).toEqual({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'RowRef', row: 1, abs: true, raw: '$1', range: { start: 0, end: 2 } },
            right: { type: 'RowRef', row: 3, abs: false, raw: '3', range: { start: 3, end: 4 } },
            range: { start: 0, end: 4 },
        });
        expect(parseFormula('1:$5')).toEqual({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'RowRef', row: 1, abs: false, raw: '1', range: { start: 0, end: 1 } },
            right: { type: 'RowRef', row: 5, abs: true, raw: '$5', range: { start: 2, end: 4 } },
            range: { start: 0, end: 4 },
        });
        expect(parseFormula('A:$C')).toEqual({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'ColRef', col: 1, abs: false, raw: 'A', range: { start: 0, end: 1 } },
            right: { type: 'ColRef', col: 3, abs: true, raw: '$C', range: { start: 2, end: 4 } },
            range: { start: 0, end: 4 },
        });
        expect(parseFormula('$A:C')).toEqual({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'ColRef', col: 1, abs: true, raw: '$A', range: { start: 0, end: 2 } },
            right: { type: 'ColRef', col: 3, abs: false, raw: 'C', range: { start: 3, end: 4 } },
            range: { start: 0, end: 4 },
        });

        // 链式整行/整列范围
        // 成对整列 / 整行范围相连（对齐 Excel 实测：`A:B:D:E`、`1:2:4:5`、`#REF!:3:4`、`#REF!:C:D`）
        const pairedCols = parseFormula('A:B:D:$E');
        expect(pairedCols).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 1 },
                right: { type: 'ColRef', col: 2 },
            },
            right: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 4, abs: false },
                right: { type: 'ColRef', col: 5, abs: true },
            },
        });
        const pairedRows = parseFormula('1:2:4:$5');
        expect(pairedRows).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'RowRef', row: 1 },
                right: { type: 'RowRef', row: 2 },
            },
            right: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'RowRef', row: 4, abs: false },
                right: { type: 'RowRef', row: 5, abs: true },
            },
        });
        // `A:B:D` 中孤立右端 `D` 按 NameRef 解析（对齐 Excel XML 实测 `SUM(A:B:D) -> #NAME?`）
        expect(parseFormula('A:B:D')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 1 },
                right: { type: 'ColRef', col: 2 },
            },
            right: { type: 'NameRef', name: 'D' },
        });
        // `C` / `R` 作为成对整列范围或函数调用仍合法
        expect(parseFormula('C:C')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'ColRef', col: 3 },
            right: { type: 'ColRef', col: 3 },
        });
        expect(parseFormula('R:R')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'ColRef', col: 18 },
            right: { type: 'ColRef', col: 18 },
        });
        expect(parseFormula('C(1)')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'C' },
        });
        // 自定义超大 maxCol 下，`TRUE:TRUE` / `FALSE:FALSE`（含表前缀）按成对整列范围解析
        expect(parseFormula('TRUE:TRUE', { maxCol: 1_000_000 })).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'ColRef', col: 364239 },
            right: { type: 'ColRef', col: 364239 },
        });
        expect(parseFormula('Sheet2!TRUE:TRUE', { maxCol: 1_000_000 })).toMatchObject({
            type: 'ScopedRef',
            prefix: { sheet: 'Sheet2' },
            target: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 364239 },
                right: { type: 'ColRef', col: 364239 },
            },
        });
        expect(parseFormula('Sheet2!FALSE:FALSE', { maxCol: 3_000_000 })).toMatchObject({
            type: 'ScopedRef',
            prefix: { sheet: 'Sheet2' },
            target: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 2768043 },
                right: { type: 'ColRef', col: 2768043 },
            },
        });
        expect(parseFormula('A1 TRUE:TRUE', { maxCol: 1_000_000 })).toMatchObject({
            type: 'BinaryExpr',
            op: ' ',
            left: { type: 'CellRef', col: 1, row: 1 },
            right: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 364239 },
                right: { type: 'ColRef', col: 364239 },
            },
        });
        expect(parseFormula('A1 FALSE:FALSE', { maxCol: 3_000_000 })).toMatchObject({
            type: 'BinaryExpr',
            op: ' ',
            left: { type: 'CellRef', col: 1, row: 1 },
            right: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 2768043 },
                right: { type: 'ColRef', col: 2768043 },
            },
        });
        // `#REF!` 参与空白交集与成对整行/整列范围
        expect(parseFormula('#REF! B1')).toMatchObject({
            type: 'BinaryExpr',
            op: ' ',
            left: { type: 'ErrorLiteral', value: '#REF!' },
            right: { type: 'CellRef', col: 2, row: 1 },
        });
        expect(parseFormula('B1 #REF!')).toMatchObject({
            type: 'BinaryExpr',
            op: ' ',
            left: { type: 'CellRef', col: 2, row: 1 },
            right: { type: 'ErrorLiteral', value: '#REF!' },
        });
        expect(parseFormula('#REF! #REF!')).toMatchObject({
            type: 'BinaryExpr',
            op: ' ',
            left: { type: 'ErrorLiteral', value: '#REF!' },
            right: { type: 'ErrorLiteral', value: '#REF!' },
        });
        expect(parseFormula('#REF!:3:4')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'ErrorLiteral', value: '#REF!' },
            right: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'RowRef', row: 3 },
                right: { type: 'RowRef', row: 4 },
            },
        });

        // 超出列上限的 `XFE:XFF` 不提升为 ColRef，保持 NameRef
        expect(parseFormula('XFE:XFF')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'NameRef', name: 'XFE' },
            right: { type: 'NameRef', name: 'XFF' },
        });
    });

    it('wraps sheet, 3D, and external workbook prefixes in ScopedRef with exact range boundary rules', () => {
        // Sheet2!A1 => ScopedRef(Sheet2, CellRef(A1))
        expect(parseFormula('Sheet2!A1')).toEqual({
            type: 'ScopedRef',
            prefix: { workbook: undefined, sheet: 'Sheet2', endSheet: undefined, quoted: false },
            prefixRange: { start: 0, end: 7 },
            target: {
                type: 'CellRef',
                col: 1,
                row: 1,
                colAbs: false,
                rowAbs: false,
                raw: 'A1',
                range: { start: 7, end: 9 },
            },
            range: { start: 0, end: 9 },
        });

        // Sheet2!A1:B2 => ScopedRef(Sheet2, BinaryExpr(':', A1, B2))
        expect(parseFormula('Sheet2!A1:B2')).toMatchObject({
            type: 'ScopedRef',
            prefix: { sheet: 'Sheet2' },
            prefixRange: { start: 0, end: 7 },
            target: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'CellRef', raw: 'A1' },
                right: { type: 'CellRef', raw: 'B2' },
            },
            range: { start: 0, end: 12 },
        });

        // Sheet2!A1:Sheet2!B2 => BinaryExpr(':', ScopedRef(Sheet2, A1), ScopedRef(Sheet2, B2))
        expect(parseFormula('Sheet2!A1:Sheet2!B2')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'ScopedRef',
                prefix: { sheet: 'Sheet2' },
                target: { type: 'CellRef', raw: 'A1' },
            },
            right: {
                type: 'ScopedRef',
                prefix: { sheet: 'Sheet2' },
                target: { type: 'CellRef', raw: 'B2' },
            },
        });

        // Sheet2!A1:INDEX(B:B,1) => BinaryExpr(':', ScopedRef(Sheet2, A1), CallExpr(INDEX, ...))
        expect(parseFormula('Sheet2!A1:INDEX(B:B,1)')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'ScopedRef',
                prefix: { sheet: 'Sheet2' },
                target: { type: 'CellRef', raw: 'A1' },
            },
            right: {
                type: 'CallExpr',
                callee: { type: 'NameRef', name: 'INDEX' },
            },
        });

        // Sheet2!A1:B2# => 动态溢出端点不并入静态 ScopedRef
        expect(parseFormula('Sheet2!A1:B2#')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'ScopedRef',
                prefix: { sheet: 'Sheet2' },
                target: { type: 'CellRef', raw: 'A1' },
            },
            right: {
                type: 'PostfixExpr',
                op: '#',
                operand: { type: 'CellRef', raw: 'B2' },
            },
        });

        // 跨表整行、整列、3D、引号表名、#REF! 与外部工作簿名称
        expect(parseFormula("'[1]Sheet 1:Sheet 3'!1:5")).toMatchObject({
            type: 'ScopedRef',
            prefix: { workbook: '1', sheet: 'Sheet 1', endSheet: 'Sheet 3', quoted: true },
            target: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'RowRef', row: 1 },
                right: { type: 'RowRef', row: 5 },
            },
        });
        expect(parseFormula("'Q1''s Data'!$A:$C")).toMatchObject({
            type: 'ScopedRef',
            prefix: { sheet: "Q1's Data", quoted: true },
            target: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 1, abs: true },
                right: { type: 'ColRef', col: 3, abs: true },
            },
        });
        // 带工作表前缀的成对整行与整列范围相连
        expect(parseFormula('Sheet2!1:2:4:$5')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'ScopedRef',
                prefix: { sheet: 'Sheet2' },
                target: {
                    type: 'BinaryExpr',
                    op: ':',
                    left: { type: 'RowRef', row: 1, abs: false },
                    right: { type: 'RowRef', row: 2, abs: false },
                },
            },
            right: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'RowRef', row: 4, abs: false },
                right: { type: 'RowRef', row: 5, abs: true },
            },
        });
        expect(parseFormula('Sheet2!A:B:D:$E')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'ScopedRef',
                prefix: { sheet: 'Sheet2' },
                target: {
                    type: 'BinaryExpr',
                    op: ':',
                    left: { type: 'ColRef', col: 1 },
                    right: { type: 'ColRef', col: 2 },
                },
            },
            right: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 4, abs: false },
                right: { type: 'ColRef', col: 5, abs: true },
            },
        });
        expect(parseFormula('Sheet2!#REF!')).toMatchObject({
            type: 'ScopedRef',
            prefix: { sheet: 'Sheet2' },
            target: { type: 'ErrorLiteral', value: '#REF!' },
        });
        expect(parseFormula('[1]!GlobalTax')).toMatchObject({
            type: 'ScopedRef',
            prefix: { workbook: '1', sheet: undefined, endSheet: undefined, quoted: false },
            target: { type: 'NameRef', name: 'GlobalTax' },
        });
        expect(parseFormula('[1]!MyUDF(1)')).toMatchObject({
            type: 'CallExpr',
            callee: {
                type: 'ScopedRef',
                prefix: { workbook: '1', sheet: undefined },
                target: { type: 'NameRef', name: 'MyUDF' },
            },
            args: [{ type: 'NumberLiteral', value: 1 }],
        });
    });

    it('parses local, table-omitted, and external workbook structured references into StructuredRef', () => {
        expect(parseFormula('[1]Sales[[#Headers],[#Data],[Col1]:[Col2]]')).toEqual({
            type: 'StructuredRef',
            spec: {
                workbook: '1',
                table: 'Sales',
                items: ['Headers', 'Data'],
                startColumn: 'Col1',
                endColumn: 'Col2',
            },
            raw: '[1]Sales[[#Headers],[#Data],[Col1]:[Col2]]',
            range: { start: 0, end: 42 },
        });

        expect(parseFormula('[[#This Row],[Unit Price]]*[[#This Row],[Qty]]')).toMatchObject({
            type: 'BinaryExpr',
            op: '*',
            left: {
                type: 'StructuredRef',
                spec: {
                    table: undefined,
                    items: ['This Row'],
                    startColumn: 'Unit Price',
                    endColumn: undefined,
                },
            },
            right: {
                type: 'StructuredRef',
                spec: {
                    table: undefined,
                    items: ['This Row'],
                    startColumn: 'Qty',
                    endColumn: undefined,
                },
            },
        });

        // Excel 16.115.3 XML 存储态：列名为 `@Rate` / `Amount(+@)` / `A]@B` 的完整公式
        expect(parseFormula('SUM(Table1[@Rate])')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'SUM' },
            args: [
                {
                    type: 'StructuredRef',
                    spec: { table: 'Table1', items: [], startColumn: '@Rate' },
                },
            ],
        });
        expect(parseFormula('_xlfn.SINGLE(SUM(Table1[Amount(+@)]))+1')).toMatchObject({
            type: 'BinaryExpr',
            op: '+',
            left: {
                type: 'CallExpr',
                callee: { type: 'NameRef', name: '_xlfn.SINGLE' },
                args: [
                    {
                        type: 'CallExpr',
                        callee: { type: 'NameRef', name: 'SUM' },
                        args: [
                            {
                                type: 'StructuredRef',
                                spec: { table: 'Table1', startColumn: 'Amount(+@)' },
                            },
                        ],
                    },
                ],
            },
            right: { type: 'NumberLiteral', value: 1 },
        });
        expect(parseFormula("SUM(_xlfn.SINGLE(Table1[A']@B]))")).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'SUM' },
            args: [
                {
                    type: 'CallExpr',
                    callee: { type: 'NameRef', name: '_xlfn.SINGLE' },
                    args: [
                        {
                            type: 'StructuredRef',
                            spec: { table: 'Table1', startColumn: 'A]@B' },
                        },
                    ],
                },
            ],
        });
    });

    it('将带引号的 Windows 工作簿路径保留在结构化引用的外层前缀', () => {
        const prefix = String.raw`'C:\InspectorFixture\Sales Q1.xlsm'!`;
        const target = 'Sales[Net Amount]';
        const source = prefix + target;
        expect(parseFormula(source)).toStrictEqual({
            type: 'ScopedRef',
            prefix: {
                workbook: String.raw`C:\InspectorFixture\Sales Q1.xlsm`,
                sheet: undefined,
                endSheet: undefined,
                quoted: true,
            },
            prefixRange: { start: 0, end: prefix.length },
            target: {
                type: 'StructuredRef',
                spec: {
                    workbook: undefined,
                    table: 'Sales',
                    items: [],
                    startColumn: 'Net Amount',
                    endColumn: undefined,
                },
                raw: target,
                range: { start: prefix.length, end: source.length },
            },
            range: { start: 0, end: source.length },
        });
    });

    it('parses workbook- and sheet-scoped structured references with "!" into ScopedRef', () => {
        expect(parseFormula('[1]!Table1[Beans Counted]')).toEqual({
            type: 'ScopedRef',
            prefix: {
                workbook: '1',
                sheet: undefined,
                endSheet: undefined,
                quoted: false,
            },
            prefixRange: { start: 0, end: 4 },
            target: {
                type: 'StructuredRef',
                spec: {
                    workbook: undefined,
                    table: 'Table1',
                    items: [],
                    startColumn: 'Beans Counted',
                    endColumn: undefined,
                },
                raw: 'Table1[Beans Counted]',
                range: { start: 4, end: 25 },
            },
            range: { start: 0, end: 25 },
        });

        expect(parseFormula('[9]!Table15[[#Totals],[GM%]]')).toMatchObject({
            type: 'ScopedRef',
            prefix: { workbook: '9', sheet: undefined, endSheet: undefined, quoted: false },
            target: {
                type: 'StructuredRef',
                spec: {
                    workbook: undefined,
                    table: 'Table15',
                    items: ['Totals'],
                    startColumn: 'GM%',
                    endColumn: undefined,
                },
            },
        });

        expect(parseFormula("'[1]'!Table1[Amount]")).toMatchObject({
            type: 'ScopedRef',
            prefix: { workbook: '1', sheet: undefined, endSheet: undefined, quoted: true },
            target: {
                type: 'StructuredRef',
                spec: { table: 'Table1', startColumn: 'Amount' },
            },
        });

        expect(parseFormula('[1]Sheet1!Table1[Amount]')).toMatchObject({
            type: 'ScopedRef',
            prefix: { workbook: '1', sheet: 'Sheet1', endSheet: undefined, quoted: false },
            target: {
                type: 'StructuredRef',
                spec: { table: 'Table1', startColumn: 'Amount' },
            },
        });

        expect(parseFormula("SUM('Q1''s Data'!Table1[Amount])")).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'SUM' },
            args: [
                {
                    type: 'ScopedRef',
                    prefix: {
                        workbook: undefined,
                        sheet: "Q1's Data",
                        endSheet: undefined,
                        quoted: true,
                    },
                    target: {
                        type: 'StructuredRef',
                        spec: { table: 'Table1', startColumn: 'Amount' },
                    },
                },
            ],
        });

        expect(parseFormula('SUM([1]!Table1[Amount]:[1]!Table1[Unit Price])')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'SUM' },
            args: [
                {
                    type: 'BinaryExpr',
                    op: ':',
                    left: {
                        type: 'ScopedRef',
                        prefix: { workbook: '1', sheet: undefined },
                        target: {
                            type: 'StructuredRef',
                            spec: { table: 'Table1', startColumn: 'Amount' },
                        },
                    },
                    right: {
                        type: 'ScopedRef',
                        prefix: { workbook: '1', sheet: undefined },
                        target: {
                            type: 'StructuredRef',
                            spec: { table: 'Table1', startColumn: 'Unit Price' },
                        },
                    },
                },
            ],
        });

        expect(
            parseFormula(
                'AVERAGEIFS([1]!Table1[Beans Counted],[1]!Table1[Date],"<="&[1]!Table1[[#This Row],[Date]])',
            ),
        ).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'AVERAGEIFS' },
            args: [
                {
                    type: 'ScopedRef',
                    prefix: { workbook: '1', sheet: undefined },
                    target: {
                        type: 'StructuredRef',
                        spec: { table: 'Table1', startColumn: 'Beans Counted' },
                    },
                },
                {
                    type: 'ScopedRef',
                    prefix: { workbook: '1', sheet: undefined },
                    target: {
                        type: 'StructuredRef',
                        spec: { table: 'Table1', startColumn: 'Date' },
                    },
                },
                {
                    type: 'BinaryExpr',
                    op: '&',
                    right: {
                        type: 'ScopedRef',
                        prefix: { workbook: '1', sheet: undefined },
                        target: {
                            type: 'StructuredRef',
                            spec: { table: 'Table1', items: ['This Row'], startColumn: 'Date' },
                        },
                    },
                },
            ],
        });
        expect(parseFormula('SUM(Sheet1![Amount])')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'SUM' },
            args: [
                {
                    type: 'ScopedRef',
                    prefix: {
                        workbook: undefined,
                        sheet: 'Sheet1',
                        endSheet: undefined,
                        quoted: false,
                    },
                    target: {
                        type: 'StructuredRef',
                        spec: {
                            workbook: undefined,
                            table: undefined,
                            items: [],
                            startColumn: 'Amount',
                            endColumn: undefined,
                        },
                    },
                },
            ],
        });

        expect(parseFormula('COUNTA(Sheet1![#Headers])')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'COUNTA' },
            args: [
                {
                    type: 'ScopedRef',
                    prefix: { workbook: undefined, sheet: 'Sheet1' },
                    target: {
                        type: 'StructuredRef',
                        spec: { table: undefined, items: ['Headers'], startColumn: undefined },
                    },
                },
            ],
        });

        expect(parseFormula('@[1]!Table1[Amount]#')).toMatchObject({
            type: 'UnaryExpr',
            op: '@',
            operand: {
                type: 'PostfixExpr',
                op: '#',
                operand: {
                    type: 'ScopedRef',
                    prefix: { workbook: '1', sheet: undefined },
                    target: {
                        type: 'StructuredRef',
                        spec: { table: 'Table1', startColumn: 'Amount' },
                    },
                },
            },
        });
    });
});
