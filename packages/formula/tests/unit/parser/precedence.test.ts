import { describe, expect, it } from 'vitest';

import { parseFormula } from '../../../src/parser/index.js';
import type { FormulaExpr } from '../../../src/parser/index.js';

/** 将 AST 压平为 S-expression，便于精确断言结合性与优先级结构。 */
function sexp(node: FormulaExpr): string {
    switch (node.type) {
        case 'NumberLiteral':
            return `num(${node.raw})`;
        case 'StringLiteral':
            return `str(${JSON.stringify(node.value)})`;
        case 'BooleanLiteral':
            return `bool(${String(node.value)})`;
        case 'ErrorLiteral':
            return `err(${node.value})`;
        case 'ArrayLiteral':
            return `arr(${node.rows.map((r) => `[${r.map(sexp).join(',')}]`).join(';')})`;
        case 'CellRef':
            return `cell(${node.raw})`;
        case 'RowRef':
            return `row(${node.raw})`;
        case 'ColRef':
            return `col(${node.raw})`;
        case 'NameRef':
            return `name(${node.name})`;
        case 'StructuredRef':
            return `sref(${node.raw})`;
        case 'ScopedRef':
            return `scoped(${node.prefix.workbook ?? ''}|${node.prefix.sheet ?? ''}|${node.prefix.endSheet ?? ''}:${sexp(node.target)})`;
        case 'UnaryExpr':
            return `(${node.op} ${sexp(node.operand)})`;
        case 'PostfixExpr':
            return `(${sexp(node.operand)} ${node.op})`;
        case 'BinaryExpr':
            return `(${node.op === ' ' ? 'INTERSECT' : node.op} ${sexp(node.left)} ${sexp(node.right)})`;
        case 'CallExpr':
            return `call(${sexp(node.callee)}(${node.args.map(sexp).join(', ')}))`;
        case 'MissingArg':
            return 'missing';
        case 'GroupExpr':
            return `grp(${sexp(node.expr)})`;
    }
}

describe('parser/precedence', () => {
    it('follows full arithmetic, concat, and comparison precedence with left associativity', () => {
        expect(sexp(parseFormula('1+2*3-4/2'))).toBe(
            '(- (+ num(1) (* num(2) num(3))) (/ num(4) num(2)))',
        );
        // 幂运算按 ECMA-376 §18.17.2.2 左结合
        expect(sexp(parseFormula('2^3^2'))).toBe('(^ (^ num(2) num(3)) num(2))');
        // 拼接低于加减、高于比较
        expect(sexp(parseFormula('1+2&3=4+5&6'))).toBe(
            '(= (& (+ num(1) num(2)) num(3)) (& (+ num(4) num(5)) num(6)))',
        );
        expect(sexp(parseFormula('A1<>B1'))).toBe('(<> cell(A1) cell(B1))');
        expect(sexp(parseFormula('A1<=B1'))).toBe('(<= cell(A1) cell(B1))');
        expect(sexp(parseFormula('A1>=B1'))).toBe('(>= cell(A1) cell(B1))');
    });

    it('matches Excel empirical rules for unary +/- and postfix % relative to ^', () => {
        // -2^2 = (-2)^2
        expect(sexp(parseFormula('-2^2'))).toBe('(^ (- num(2)) num(2))');
        // 2^-3 = 2^(-3)
        expect(sexp(parseFormula('2^-3'))).toBe('(^ num(2) (- num(3)))');
        // -2^-3 = (-2)^(-3)
        expect(sexp(parseFormula('-2^-3'))).toBe('(^ (- num(2)) (- num(3)))');
        // 10%^2 = (10%)^2
        expect(sexp(parseFormula('10%^2'))).toBe('(^ (num(10) %) num(2))');
        // -10%^2 = (-(10%))^2
        expect(sexp(parseFormula('-10%^2'))).toBe('(^ (- (num(10) %)) num(2))');
        // 10%% = (10%)%
        expect(sexp(parseFormula('10%%'))).toBe('((num(10) %) %)');
        // 一元 + 与连续一元 +/-
        expect(sexp(parseFormula('+A1'))).toBe('(+ cell(A1))');
        expect(sexp(parseFormula('--5'))).toBe('(- (- num(5)))');
        expect(sexp(parseFormula('+-5'))).toBe('(+ (- num(5)))');
    });

    it('ranks ":" > whitespace intersection > "@" > "," union per Excel empirical rules', () => {
        // AREAS((A1:B1,C1:D1 D1:E1)) => (A1:B1) , ((C1:D1) INTERSECT (D1:E1))
        expect(sexp(parseFormula('AREAS((A1:B1,C1:D1 D1:E1))'))).toBe(
            'call(name(AREAS)(grp((, (: cell(A1) cell(B1)) (INTERSECT (: cell(C1) cell(D1)) (: cell(D1) cell(E1)))))))',
        );
        // 括号强制联合先于交集
        expect(sexp(parseFormula('AREAS(((A1:B1,C1:D1) D1:E1))'))).toBe(
            'call(name(AREAS)(grp((INTERSECT grp((, (: cell(A1) cell(B1)) (: cell(C1) cell(D1)))) (: cell(D1) cell(E1))))))',
        );
        // 多个连续空格合并为单个交集运算符
        expect(sexp(parseFormula('SUM(A1:C1   B1:D1)'))).toBe(
            'call(name(SUM)((INTERSECT (: cell(A1) cell(C1)) (: cell(B1) cell(D1)))))',
        );
        // 括号表达式之间以空白构成交集
        expect(sexp(parseFormula('SUM((A1:C1)  (B1:D1))'))).toBe(
            'call(name(SUM)((INTERSECT grp((: cell(A1) cell(C1))) grp((: cell(B1) cell(D1))))))',
        );
        // 整列与整行交集 `A:C 1:3`
        expect(sexp(parseFormula('SUM(A:C 1:3)'))).toBe(
            'call(name(SUM)((INTERSECT (: col(A) col(C)) (: row(1) row(3)))))',
        );
        // `@` 低于 `:` 与空格交集，高于 `,` 与 `+`
        expect(sexp(parseFormula('@A1:A10'))).toBe('(@ (: cell(A1) cell(A10)))');
        expect(sexp(parseFormula('@A1:C1 B1:D1'))).toBe(
            '(@ (INTERSECT (: cell(A1) cell(C1)) (: cell(B1) cell(D1))))',
        );
        expect(sexp(parseFormula('@A1,B1'))).toBe('(, (@ cell(A1)) cell(B1))');
        expect(sexp(parseFormula('@A1+1'))).toBe('(+ (@ cell(A1)) num(1))');
    });

    it('ranks "#" spill and tight call above ":" and separates spaced "(...)" as intersection', () => {
        expect(sexp(parseFormula('C5#:D5'))).toBe('(: (cell(C5) #) cell(D5))');
        expect(sexp(parseFormula('A1:B2#'))).toBe('(: cell(A1) (cell(B2) #))');
        expect(sexp(parseFormula('A:B#'))).toBe('(: name(A) (name(B) #))');
        expect(sexp(parseFormula('Sheet2!A:B#'))).toBe('(: scoped(|Sheet2|:name(A)) (name(B) #))');
        expect(sexp(parseFormula('A:B:D#'))).toBe('(: (: col(A) col(B)) (name(D) #))');
        // `%` 低于 `:`，因此 `A:B%` 仍为 `(A:B)%`
        expect(sexp(parseFormula('A:B%'))).toBe('((: col(A) col(B)) %)');
        expect(sexp(parseFormula('LAMBDA(x,x+1)(5)'))).toBe(
            'call(call(name(LAMBDA)(name(x), (+ name(x) num(1))))(num(5)))',
        );
        // `)` 与 `(` 间存在空白时按空白交集处理，不触发高阶调用
        expect(sexp(parseFormula('INDEX(A1:C3,0,1) (B1:B3)'))).toBe(
            '(INTERSECT call(name(INDEX)((: cell(A1) cell(C3)), num(0), num(1))) grp((: cell(B1) cell(B3))))',
        );
        // `:` 两侧空白为普通空白，不触发交集
        expect(sexp(parseFormula('SUM( A1 : B1 )'))).toBe('call(name(SUM)((: cell(A1) cell(B1))))');
        // 链式 `:` 左结合
        expect(sexp(parseFormula('A1:B1:C1'))).toBe('(: (: cell(A1) cell(B1)) cell(C1))');
    });

    it('produces JSON-serializable ASTs with exact outer TextRanges', () => {
        const source = '  -10%^2 + SUM( A1 : B2 )  ';
        const ast = parseFormula(source);
        expect(ast.range).toEqual({ start: 2, end: 25 });
        expect(source.slice(ast.range.start, ast.range.end)).toBe('-10%^2 + SUM( A1 : B2 )');
        expect(() => JSON.stringify(ast)).not.toThrow();
    });
});
