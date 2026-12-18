import type { SheetPrefix, StructuredRefSpec } from '../lexer/index.js';
import type { FormulaExpr } from '../parser/index.js';
import type { TextRange } from '../primitives/index.js';

/**
 * 规范化静态矩形区域（单格、矩形区域、整行或整列；倒置端点如 `B2:A1` 按 `min/max` 规范化）。
 * @public
 */
export interface StaticRange {
    readonly prefix: SheetPrefix | undefined;
    readonly startRow: number | undefined;
    readonly endRow: number | undefined;
    readonly startCol: number | undefined;
    readonly endCol: number | undefined;
    readonly range: TextRange;
}

/**
 * 从公式 AST 收集出的引用条目。
 * @public
 */
export type FormulaReference =
    | {
          readonly type: 'staticRange';
          readonly ref: StaticRange;
      }
    | {
          readonly type: 'name';
          readonly prefix: SheetPrefix | undefined;
          readonly name: string;
          readonly range: TextRange;
      }
    | {
          readonly type: 'structured';
          readonly prefix: SheetPrefix | undefined;
          readonly spec: StructuredRefSpec;
          readonly range: TextRange;
      };

function extractUnscopedStaticRange(
    node: FormulaExpr,
    prefix: SheetPrefix | undefined,
    range: TextRange,
): StaticRange | undefined {
    if (node.type === 'CellRef') {
        return {
            prefix,
            startRow: node.row,
            endRow: node.row,
            startCol: node.col,
            endCol: node.col,
            range,
        };
    }
    if (node.type === 'RowRef') {
        return {
            prefix,
            startRow: node.row,
            endRow: node.row,
            startCol: undefined,
            endCol: undefined,
            range,
        };
    }
    if (node.type === 'ColRef') {
        return {
            prefix,
            startRow: undefined,
            endRow: undefined,
            startCol: node.col,
            endCol: node.col,
            range,
        };
    }
    if (node.type === 'BinaryExpr' && node.op === ':') {
        const { left, right } = node;
        if (left.type === 'CellRef' && right.type === 'CellRef') {
            return {
                prefix,
                startRow: Math.min(left.row, right.row),
                endRow: Math.max(left.row, right.row),
                startCol: Math.min(left.col, right.col),
                endCol: Math.max(left.col, right.col),
                range,
            };
        }
        if (left.type === 'RowRef' && right.type === 'RowRef') {
            return {
                prefix,
                startRow: Math.min(left.row, right.row),
                endRow: Math.max(left.row, right.row),
                startCol: undefined,
                endCol: undefined,
                range,
            };
        }
        if (left.type === 'ColRef' && right.type === 'ColRef') {
            return {
                prefix,
                startRow: undefined,
                endRow: undefined,
                startCol: Math.min(left.col, right.col),
                endCol: Math.max(left.col, right.col),
                range,
            };
        }
    }
    return undefined;
}

/**
 * 若节点为静态单格、区域、整行或整列引用（含可选 `ScopedRef`），返回规范化 `StaticRange`；否则返回 `undefined`。
 * @public
 */
export function extractStaticRange(node: FormulaExpr): StaticRange | undefined {
    if (node.type === 'ScopedRef') {
        return extractUnscopedStaticRange(node.target, node.prefix, node.range);
    }
    return extractUnscopedStaticRange(node, undefined, node.range);
}

/**
 * 按源码顺序收集公式中的全部静态引用、名称引用与结构化引用（保留每次出现及对应 `TextRange`）。
 *
 * 常规无前缀函数调用名（`CallExpr.callee` 为 `NameRef`）不作为定义名称引用收集；
 * 带前缀外部/工作表调用（如 `[1]!MyUDF(1)`）与高阶调用被调表达式仍会正常遍历。
 * @public
 */
export function collectReferences(node: FormulaExpr): readonly FormulaReference[] {
    const refs: FormulaReference[] = [];
    const stack: FormulaExpr[] = [node];

    while (stack.length > 0) {
        const cur = stack.pop();
        if (cur === undefined) {
            break;
        }

        const staticRange = extractStaticRange(cur);
        if (staticRange !== undefined) {
            refs.push({ type: 'staticRange', ref: staticRange });
            continue;
        }

        switch (cur.type) {
            case 'ScopedRef': {
                if (cur.target.type === 'NameRef') {
                    refs.push({
                        type: 'name',
                        prefix: cur.prefix,
                        name: cur.target.name,
                        range: cur.range,
                    });
                } else if (cur.target.type === 'StructuredRef') {
                    refs.push({
                        type: 'structured',
                        prefix: cur.prefix,
                        spec: cur.target.spec,
                        range: cur.range,
                    });
                } else if (cur.target.type !== 'ErrorLiteral') {
                    stack.push(cur.target);
                }
                break;
            }
            case 'NameRef': {
                refs.push({
                    type: 'name',
                    prefix: undefined,
                    name: cur.name,
                    range: cur.range,
                });
                break;
            }
            case 'StructuredRef': {
                refs.push({
                    type: 'structured',
                    prefix: undefined,
                    spec: cur.spec,
                    range: cur.range,
                });
                break;
            }
            case 'CallExpr': {
                for (let i = cur.args.length - 1; i >= 0; i -= 1) {
                    const arg = cur.args[i];
                    if (arg !== undefined) {
                        stack.push(arg);
                    }
                }
                if (cur.callee.type !== 'NameRef') {
                    stack.push(cur.callee);
                }
                break;
            }
            case 'BinaryExpr': {
                stack.push(cur.right, cur.left);
                break;
            }
            case 'UnaryExpr':
            case 'PostfixExpr': {
                stack.push(cur.operand);
                break;
            }
            case 'GroupExpr': {
                stack.push(cur.expr);
                break;
            }
            case 'NumberLiteral':
            case 'StringLiteral':
            case 'BooleanLiteral':
            case 'ErrorLiteral':
            case 'ArrayLiteral':
            case 'CellRef':
            case 'RowRef':
            case 'ColRef':
            case 'MissingArg': {
                break;
            }
        }
    }

    return refs;
}

/**
 * 前序遍历 AST 全部节点（迭代显式栈实现，对超长平铺链式表达式无调用栈溢出风险）。
 * @public
 */
export function walkFormula(node: FormulaExpr, visitor: (node: FormulaExpr) => void): void {
    const stack: FormulaExpr[] = [node];

    while (stack.length > 0) {
        const cur = stack.pop();
        if (cur === undefined) {
            break;
        }
        visitor(cur);

        switch (cur.type) {
            case 'ArrayLiteral': {
                for (let r = cur.rows.length - 1; r >= 0; r -= 1) {
                    const row = cur.rows[r];
                    if (row !== undefined) {
                        for (let c = row.length - 1; c >= 0; c -= 1) {
                            const item = row[c];
                            if (item !== undefined) {
                                stack.push(item);
                            }
                        }
                    }
                }
                break;
            }
            case 'ScopedRef': {
                stack.push(cur.target);
                break;
            }
            case 'UnaryExpr':
            case 'PostfixExpr': {
                stack.push(cur.operand);
                break;
            }
            case 'BinaryExpr': {
                stack.push(cur.right, cur.left);
                break;
            }
            case 'CallExpr': {
                for (let i = cur.args.length - 1; i >= 0; i -= 1) {
                    const arg = cur.args[i];
                    if (arg !== undefined) {
                        stack.push(arg);
                    }
                }
                stack.push(cur.callee);
                break;
            }
            case 'GroupExpr': {
                stack.push(cur.expr);
                break;
            }
            case 'NumberLiteral':
            case 'StringLiteral':
            case 'BooleanLiteral':
            case 'ErrorLiteral':
            case 'CellRef':
            case 'RowRef':
            case 'ColRef':
            case 'NameRef':
            case 'StructuredRef':
            case 'MissingArg': {
                break;
            }
        }
    }
}
