import { describe, expect, it } from 'vitest';

import { FormulaError } from '../../../src/primitives/index.js';
import { shiftFormula } from '../../../src/transforms/index.js';

describe('transforms/shiftFormula', () => {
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
        expect(shiftFormula('SUM(XFD1048576)', 1, 0)).toBe('SUM(#REF!)');
        expect(shiftFormula('SUM(XFD1)', 0, 1)).toBe('SUM(#REF!)');
        expect(shiftFormula('A1', -1, 0)).toBe('#REF!');
        expect(shiftFormula('A1', 0, -1)).toBe('#REF!');

        // 静态区域单端上溢 / 下溢 -> 整个区域坍缩为单个 #REF!
        expect(shiftFormula('SUM($A$1:XFD1)', 0, 1)).toBe('SUM(#REF!)');
        expect(shiftFormula('SUM(A1:$C$1)', -1, 0)).toBe('SUM(#REF!)');
        expect(shiftFormula('SUM(A1:$C$1)', 0, -1)).toBe('SUM(#REF!)');
        expect(shiftFormula('SUM(A1 : $C$1)', -1, 0)).toBe('SUM(#REF!)');

        // 整行 / 整列范围单端越界 -> 整个范围坍缩为单个 #REF!
        expect(shiftFormula('SUM(1048575:1048576)', 1, 0)).toBe('SUM(#REF!)');
        expect(shiftFormula('SUM(1:$5)', -1, 0)).toBe('SUM(#REF!)');
        expect(shiftFormula('SUM(XFC:XFD)', 0, 1)).toBe('SUM(#REF!)');
        expect(shiftFormula('SUM(A:$C)', 0, -1)).toBe('SUM(#REF!)');
    });

    it('preserves sheet/3D prefixes, spill #, and ":" for dynamic, chained, and dual-prefixed ranges', () => {
        // 跨表 / 引号表名 / 跨表静态区域 / 跨表整行 / 3D 引用越界 -> 保留表前缀
        expect(shiftFormula('SUM(Sheet2!XFD1048576)', 1, 0)).toBe('SUM(Sheet2!#REF!)');
        expect(shiftFormula('SUM(Sheet2!A1:B2)', -1, 0)).toBe('SUM(Sheet2!#REF!)');
        expect(shiftFormula("SUM('Q1''s Data'!XFD1)", 0, 1)).toBe("SUM('Q1''s Data'!#REF!)");
        expect(shiftFormula('SUM(Sheet2!1048576:1048576)', 1, 0)).toBe('SUM(Sheet2!#REF!)');
        expect(shiftFormula('SUM(Sheet1:Sheet2!A1)', -1, 0)).toBe('SUM(Sheet1:Sheet2!#REF!)');
        expect(shiftFormula('SUM(Sheet2!A1:B2)', 1, 2)).toBe('SUM(Sheet2!C2:D3)');

        // 溢出后缀 `#` 保留
        expect(shiftFormula('SUM(A1#)', 1, 0)).toBe('SUM(A2#)');
        expect(shiftFormula('SUM(A1#)', -1, 0)).toBe('SUM(#REF!#)');
        expect(shiftFormula('SUM(C5#:D5)', -5, 0)).toBe('SUM(#REF!#:#REF!)');

        // 动态范围、链式 `:` 与双前缀范围各自独立处理并保留 `:`
        expect(shiftFormula('SUM(A1:INDEX(B:B,1))', -1, 0)).toBe('SUM(#REF!:INDEX(B:B,1))');
        expect(shiftFormula('SUM(A1:B1:C1)', -1, 0)).toBe('SUM(#REF!:#REF!)');
        expect(shiftFormula('SUM(A1:B2:C2)', -1, 0)).toBe('SUM(#REF!:C1)');
        expect(shiftFormula('SUM(Sheet2!A1:Sheet2!B2)', -1, 0)).toBe('SUM(Sheet2!#REF!:Sheet2!B1)');
        expect(shiftFormula('SUM(Sheet2!A1:B2#)', -1, 0)).toBe('SUM(Sheet2!#REF!:B1#)');
        expect(shiftFormula('SUM(Sheet2!A1:B1#)', -1, 0)).toBe('SUM(Sheet2!#REF!:#REF!#)');
    });

    it('supports custom grid bounds, extreme safe-integer offsets, and wide chains without stack overflow', () => {
        expect(shiftFormula('B2', 1, 1, { maxRow: 2, maxCol: 2 })).toBe('#REF!');
        expect(shiftFormula('A1', 1, 1, { maxRow: 2, maxCol: 2 })).toBe('B2');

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

    it('validates offset integers and formula syntax strictly', () => {
        expect(() => shiftFormula('A1', Number.NaN, 0)).toThrow(RangeError);
        expect(() => shiftFormula('A1', 0, Number.POSITIVE_INFINITY)).toThrow(RangeError);
        expect(() => shiftFormula('A1', 1.5, 0)).toThrow(RangeError);
        expect(() => shiftFormula('A1', 0, Number.MAX_SAFE_INTEGER + 1)).toThrow(RangeError);
        expect(() => shiftFormula('A1', 0, 0, { maxRow: 0 })).toThrow(RangeError);

        // 即使偏移量为 (0, 0)，仍须校验公式合法性
        expect(() => shiftFormula('=A1', 0, 0)).toThrow(FormulaError);
        expect(() => shiftFormula('', 0, 0)).toThrow(FormulaError);
        expect(() => shiftFormula('A1+', 1, 0)).toThrow(FormulaError);
    });
});
