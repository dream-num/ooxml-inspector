import { describe, expect, it } from 'vitest';

import { parseFormula } from '../../../src/parser/index.js';
import { FormulaError } from '../../../src/primitives/index.js';
import { shiftFormula } from '../../../src/transforms/index.js';

function expectShiftRoundtrip(
    source: string,
    rowOffset: number,
    colOffset: number,
    expected: string,
): string {
    const shifted = shiftFormula(source, rowOffset, colOffset);
    expect(shifted).toBe(expected);
    // 偏移后的公式必须可被同包解析器无错读回
    expect(() => parseFormula(shifted)).not.toThrow();
    return shifted;
}

describe('transforms/shiftFormula', () => {
    it('仅移动 Unicode 表前缀后的相对坐标', () => {
        for (const sheet of [
            '金额💰',
            'हिन्दी',
            'e\u0301cole',
            'AA·BB',
            'A—B',
            '①',
            "'Data set'",
            "'A！B'",
            '[1]金额💰',
        ]) {
            expectShiftRoundtrip(`${sheet}!A1`, 1, 1, `${sheet}!B2`);
            expectShiftRoundtrip(`SUM(${sheet}!$A1:A$1)`, 1, 1, `SUM(${sheet}!$A2:B$1)`);
            if (!sheet.startsWith("'")) {
                expectShiftRoundtrip(`SUM(${sheet}:End_!A1)`, 1, 1, `SUM(${sheet}:End_!B2)`);
            }
        }
        expectShiftRoundtrip('SUM([1]①:金额💰!A1)', 1, 1, 'SUM([1]①:金额💰!B2)');
        expectShiftRoundtrip('①!A1:金额💰!B2', 1, 1, '①!B2:金额💰!C3');
        expectShiftRoundtrip('①!A1:B2:金额💰!C2', 1, 1, '①!B2:C3:金额💰!D3');
    });

    it('shifts relative coordinates losslessly while preserving locked refs, trivia, and non-shiftable items', () => {
        // (0, 0) 偏移：校验后原样返回，保留大小写、空白与冗余括号
        expect(shiftFormula(' sum( a1 : b2 ) + $c$3 ', 0, 0)).toBe(' sum( a1 : b2 ) + $c$3 ');

        // Excel 实测基线：仅偏移非 $ 锁定维；函数名 LOG10 与字符串 "A1" 不变
        expect(shiftFormula('A1+$B1+A$1+$B$1+LOG10(100)+LEN("A1")', 1, 0)).toBe(
            'A2+$B2+A$1+$B$1+LOG10(100)+LEN("A1")',
        );

        // 非零偏移下未变动的锁定引用保留原文大小写，仅改写坐标发生变化的节点
        expect(shiftFormula("sum( a1 : $b$2 ) + a$1 + $b2 + Table1['@Rate] + MyName", 1, 0)).toBe(
            "sum( A2 : $b$2 ) + a$1 + $B3 + Table1['@Rate] + MyName",
        );

        // 列平移与行列同时平移
        expect(shiftFormula('Z1+$Z1+Z$1+$Z$1', 0, 1)).toBe('AA1+$Z1+AA$1+$Z$1');
        expect(shiftFormula('B2:D5', -1, -1)).toBe('A1:C4');

        // 整行 / 整列范围平移（含空白与单边锁定）
        expect(shiftFormula('SUM( 1 : $5 ) + SUM( a : $c )', 2, 3)).toBe(
            'SUM( 3 : $5 ) + SUM( D : $c )',
        );

        // 外部表结构化引用与本地名称保持原样，不发生偏移
        expect(
            shiftFormula(
                'AVERAGEIFS([1]!Table1[Beans Counted],[1]!Table1[Date],"<="&A1)+[1]!MyUDF(B2)',
                3,
                2,
            ),
        ).toBe('AVERAGEIFS([1]!Table1[Beans Counted],[1]!Table1[Date],"<="&C4)+[1]!MyUDF(D5)');

        // 高阶调用 callee 内部的相对引用同样被正确偏移
        expect(shiftFormula('LAMBDA(x, a1 + x)(b1)', 1, 0)).toBe('LAMBDA(x, A2 + x)(B2)');
    });

    it('collapses out-of-bounds single refs and static areas to #REF! matching Excel rules', () => {
        // 单格行/列上溢与下溢
        expectShiftRoundtrip('SUM(XFD1048576)', 1, 0, 'SUM(#REF!)');
        expectShiftRoundtrip('SUM(XFD1)', 0, 1, 'SUM(#REF!)');
        expectShiftRoundtrip('A1', -1, 0, '#REF!');
        expectShiftRoundtrip('A1', 0, -1, '#REF!');

        // 静态区域单端上溢 / 下溢 -> 整个区域坍缩为单个 #REF!
        expectShiftRoundtrip('SUM($A$1:XFD1)', 0, 1, 'SUM(#REF!)');
        expectShiftRoundtrip('SUM(A1:$C$1)', -1, 0, 'SUM(#REF!)');
        expectShiftRoundtrip('SUM(A1:$C$1)', 0, -1, 'SUM(#REF!)');
        expectShiftRoundtrip('SUM(A1 : $C$1)', -1, 0, 'SUM(#REF!)');

        // 整行 / 整列范围单端越界 -> 整个范围坍缩为单个 #REF!
        expectShiftRoundtrip('SUM(1048575:1048576)', 1, 0, 'SUM(#REF!)');
        expectShiftRoundtrip('SUM(1:$5)', -1, 0, 'SUM(#REF!)');
        expectShiftRoundtrip('SUM(XFC:XFD)', 0, 1, 'SUM(#REF!)');
        expectShiftRoundtrip('SUM(A:$C)', 0, -1, 'SUM(#REF!)');
    });

    it('preserves sheet/3D prefixes, spill #, intersection, and ":" for dynamic, paired, and dual-prefixed ranges', () => {
        // 跨表 / 引号表名 / 跨表静态区域 / 跨表整行 / 3D 引用越界 -> 保留表前缀
        expectShiftRoundtrip('SUM(Sheet2!XFD1048576)', 1, 0, 'SUM(Sheet2!#REF!)');
        expectShiftRoundtrip('SUM(Sheet2!A1:B2)', -1, 0, 'SUM(Sheet2!#REF!)');
        expectShiftRoundtrip("SUM('Q1''s Data'!XFD1)", 0, 1, "SUM('Q1''s Data'!#REF!)");
        expectShiftRoundtrip('SUM(Sheet2!1048576:1048576)', 1, 0, 'SUM(Sheet2!#REF!)');
        expectShiftRoundtrip('SUM(Sheet1:Sheet2!A1)', -1, 0, 'SUM(Sheet1:Sheet2!#REF!)');
        expectShiftRoundtrip('SUM(Sheet2!A1:B2)', 1, 2, 'SUM(Sheet2!C2:D3)');

        // 空格交集单端/双端越界后保留 `#REF!` 并可无损再解析为交集 AST
        const interLeft = expectShiftRoundtrip('A1 B2', -1, 0, '#REF! B1');
        expect(parseFormula(interLeft)).toMatchObject({
            type: 'BinaryExpr',
            op: ' ',
            left: { type: 'ErrorLiteral', value: '#REF!' },
            right: { type: 'CellRef', col: 2, row: 1, range: { start: 6, end: 8 } },
        });
        const interRight = expectShiftRoundtrip('B2 A1', -1, 0, 'B1 #REF!');
        expect(parseFormula(interRight)).toMatchObject({
            type: 'BinaryExpr',
            op: ' ',
            left: { type: 'CellRef', col: 2, row: 1, range: { start: 0, end: 2 } },
            right: { type: 'ErrorLiteral', value: '#REF!' },
        });
        expectShiftRoundtrip('SUM(A1:B2 A2:C3)', -1, 0, 'SUM(#REF! A1:C2)');
        expectShiftRoundtrip('SUM(A2:C3 A1:B2)', -1, 0, 'SUM(A1:C2 #REF!)');

        // 溢出后缀 `#` 保留
        expectShiftRoundtrip('SUM(A1#)', 1, 0, 'SUM(A2#)');
        expectShiftRoundtrip('SUM(A1#)', -1, 0, 'SUM(#REF!#)');
        expectShiftRoundtrip('SUM(C5#:D5)', -5, 0, 'SUM(#REF!#:#REF!)');

        // 动态范围、链式单格、双前缀范围与成对整行/整列范围各自独立处理并保留 `:`
        expectShiftRoundtrip('SUM(A1:INDEX(B:B,1))', -1, 0, 'SUM(#REF!:INDEX(B:B,1))');
        expectShiftRoundtrip('SUM(A1:B1:C1)', -1, 0, 'SUM(#REF!:#REF!)');
        expectShiftRoundtrip('SUM(A1:B2:C2)', -1, 0, 'SUM(#REF!:C1)');
        expectShiftRoundtrip('SUM(Sheet2!A1:Sheet2!B2)', -1, 0, 'SUM(Sheet2!#REF!:Sheet2!B1)');
        expectShiftRoundtrip('SUM(Sheet2!A1:B2#)', -1, 0, 'SUM(Sheet2!#REF!:B1#)');
        expectShiftRoundtrip('SUM(Sheet2!A1:B1#)', -1, 0, 'SUM(Sheet2!#REF!:#REF!#)');

        const rowPaired = expectShiftRoundtrip('SUM(1:2:4:$5)', -1, 0, 'SUM(#REF!:3:$5)');
        expect(parseFormula(rowPaired)).toMatchObject({
            type: 'CallExpr',
            args: [
                {
                    type: 'BinaryExpr',
                    op: ':',
                    left: { type: 'ErrorLiteral', value: '#REF!' },
                    right: {
                        type: 'BinaryExpr',
                        op: ':',
                        left: { type: 'RowRef', row: 3, abs: false },
                        right: { type: 'RowRef', row: 5, abs: true },
                    },
                },
            ],
        });
        const colPaired = expectShiftRoundtrip('SUM(A:B:D:$E)', 0, -1, 'SUM(#REF!:C:$E)');
        expect(parseFormula(colPaired)).toMatchObject({
            type: 'CallExpr',
            args: [
                {
                    type: 'BinaryExpr',
                    op: ':',
                    left: { type: 'ErrorLiteral', value: '#REF!' },
                    right: {
                        type: 'BinaryExpr',
                        op: ':',
                        left: { type: 'ColRef', col: 3, abs: false },
                        right: { type: 'ColRef', col: 5, abs: true },
                    },
                },
            ],
        });
        expectShiftRoundtrip('SUM(Sheet2!1:2:4:5)', -1, 0, 'SUM(Sheet2!#REF!:3:4)');
        expectShiftRoundtrip('SUM(Sheet2!A:B:D:E)', 0, -1, 'SUM(Sheet2!#REF!:C:D)');
        const colWithName = expectShiftRoundtrip('SUM(A:B:D)', 0, -1, 'SUM(#REF!:D)');
        expect(parseFormula(colWithName)).toMatchObject({
            type: 'CallExpr',
            args: [
                {
                    type: 'BinaryExpr',
                    op: ':',
                    left: { type: 'ErrorLiteral', value: '#REF!' },
                    right: { type: 'NameRef', name: 'D' },
                },
            ],
        });
    });

    it('supports custom grid bounds, extreme safe-integer offsets, and wide chains without stack overflow', () => {
        expect(shiftFormula('B2', 1, 1, { maxRow: 2, maxCol: 2 })).toBe('#REF!');
        expect(shiftFormula('A1', 1, 1, { maxRow: 2, maxCol: 2 })).toBe('B2');

        // 自定义超大 maxCol 下偏移落到 TRUE / FALSE 列时，仍可按同配置无损重解析为 ColRef
        const largeCols = { maxCol: 1_000_000 };
        const shiftedScopedTrue = shiftFormula('Sheet2!TRUD:TRUD', 0, 1, largeCols);
        expect(shiftedScopedTrue).toBe('Sheet2!TRUE:TRUE');
        expect(parseFormula(shiftedScopedTrue, largeCols)).toMatchObject({
            type: 'ScopedRef',
            prefix: { sheet: 'Sheet2' },
            target: {
                type: 'BinaryExpr',
                op: ':',
                left: { type: 'ColRef', col: 364239 },
                right: { type: 'ColRef', col: 364239 },
            },
        });
        const shiftedBareTrue = shiftFormula('TRUD:TRUD', 0, 1, largeCols);
        expect(shiftedBareTrue).toBe('TRUE:TRUE');
        expect(parseFormula(shiftedBareTrue, largeCols)).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'ColRef', col: 364239 },
            right: { type: 'ColRef', col: 364239 },
        });

        // 极大/极小安全整数偏移不产生浮点精度误判
        expect(shiftFormula('A1+$B$2', Number.MAX_SAFE_INTEGER, 0)).toBe('#REF!+$B$2');
        expect(shiftFormula('A1+$B$2', Number.MIN_SAFE_INTEGER, 0)).toBe('#REF!+$B$2');
        expect(shiftFormula('1:2', Number.MAX_SAFE_INTEGER, 0)).toBe('#REF!');
        expect(shiftFormula('A:B', 0, Number.MAX_SAFE_INTEGER)).toBe('#REF!');

        // 超长左结合链迭代遍历不爆栈
        const wideChain = Array.from({ length: 2000 }, (_, i) => `A${i + 1}`).join('+');
        const shifted = shiftFormula(wideChain, 1, 1);
        expect(shifted.startsWith('B2+B3+B4+')).toBe(true);
        expect(shifted.endsWith('+B2000+B2001')).toBe(true);
    });

    it('wraps out-of-bounds references modulo grid bounds when overflow is "wrap" (Excel shared-formula XML mode)', () => {
        const wrap = { overflow: 'wrap' as const };

        // Excel 16.115.3 实测共享公式越界回绕：单格、静态区域（端点不重排）、整行、整列与负偏移
        expect(shiftFormula('A1048576', 1, 0, wrap)).toBe('A1');
        expect(shiftFormula('SUM(A1048575:A1048576)', 1, 0, wrap)).toBe('SUM(A1048576:A1)');
        expect(shiftFormula('XFD1', 0, 1, wrap)).toBe('A1');
        expect(shiftFormula('SUM(XFC1:XFD1)', 0, 1, wrap)).toBe('SUM(XFD1:A1)');
        expect(shiftFormula('SUM(1048576:1048576)', 1, 0, wrap)).toBe('SUM(1:1)');
        expect(shiftFormula('SUM(XFD:XFD)', 0, 1, wrap)).toBe('SUM(A:A)');
        expect(shiftFormula('A1+1', 1, -1, wrap)).toBe('XFD2+1');
        expect(shiftFormula('A1+1', -1, 0, wrap)).toBe('A1048576+1');
        expect(shiftFormula('SUM(1:2)', -1, 0, wrap)).toBe('SUM(1048576:1)');
        expect(shiftFormula('SUM(A:B)', 0, -1, wrap)).toBe('SUM(XFD:A)');

        // 锁定维不受回绕影响，跨表前缀与满周期无变动引用保留原文
        expect(shiftFormula('Sheet2!$A1+a$1048576+a1', 1, -1, wrap)).toBe(
            'Sheet2!$A2+XFD$1048576+XFD2',
        );
        expect(shiftFormula('a1+b2', 1048576, 16384, wrap)).toBe('a1+b2');

        // 极大/极小安全整数偏移不溢出
        expect(shiftFormula('A1', Number.MAX_SAFE_INTEGER, 0, wrap)).toBe('A1048576');
        expect(shiftFormula('A1', Number.MIN_SAFE_INTEGER, 0, wrap)).toBe('A2');

        // 自定义小网格回绕
        expect(shiftFormula('B3:C4', 2, 2, { maxRow: 4, maxCol: 4, overflow: 'wrap' })).toBe(
            'D1:A2',
        );
    });

    it('validates offset integers and formula syntax strictly', () => {
        expect(() => shiftFormula('A1', Number.NaN, 0)).toThrow(RangeError);
        expect(() => shiftFormula('A1', 0, Number.POSITIVE_INFINITY)).toThrow(RangeError);
        expect(() => shiftFormula('A1', 1.5, 0)).toThrow(RangeError);
        expect(() => shiftFormula('A1', 0, Number.MAX_SAFE_INTEGER + 1)).toThrow(RangeError);
        expect(() => shiftFormula('A1', 0, 0, { maxRow: 0 })).toThrow(RangeError);
        expect(() => shiftFormula('A1', 1, 0, { overflow: 'invalid' as 'ref' })).toThrow(
            RangeError,
        );

        // 即使偏移量为 (0, 0)，仍须校验公式合法性
        expect(() => shiftFormula('=A1', 0, 0)).toThrow(FormulaError);
        expect(() => shiftFormula('', 0, 0)).toThrow(FormulaError);
        expect(() => shiftFormula('A1+', 1, 0)).toThrow(FormulaError);
    });
});
