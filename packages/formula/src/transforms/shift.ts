import { parseFormula } from '../parser/index.js';
import type { CellRef, ColRef, FormulaExpr, ParseFormulaOptions, RowRef } from '../parser/index.js';
import {
    DEFAULT_MAX_COL,
    DEFAULT_MAX_ROW,
    formatCellAtom,
    formatColAtom,
    formatRowAtom,
    shiftCellAtom,
    shiftColAtom,
    shiftRowAtom,
} from '../primitives/index.js';
import type { ShiftOverflowMode } from '../primitives/index.js';

/**
 * `shiftFormula` 可选配置项。
 * @public
 */
export interface ShiftFormulaOptions extends ParseFormulaOptions {
    /**
     * 相对引用偏移越界时的处理策略：
     * - `'ref'`（默认）：对齐 Excel 复制单元格公式语义，越界坍缩为 `#REF!`；
     * - `'wrap'`：对齐 Excel 从 `.xlsx` XML 加载 `<f t="shared"/>` 语义，按 `maxRow × maxCol` 网格取模回绕且静态区域端点不重排。
     */
    readonly overflow?: ShiftOverflowMode;
}

interface SpanPatch {
    readonly start: number;
    readonly end: number;
    readonly replacement: string;
}

function assertSafeIntegerOffset(name: string, value: number): void {
    if (!Number.isSafeInteger(value)) {
        throw new RangeError(`${name} must be a safe integer, got ${String(value)}`);
    }
}

function pushCellPatch(
    patches: SpanPatch[],
    node: CellRef,
    rowOffset: number,
    colOffset: number,
    maxRow: number,
    maxCol: number,
    overflow: ShiftOverflowMode,
): boolean {
    const next = shiftCellAtom(node, rowOffset, colOffset, maxRow, maxCol, overflow);
    if (next === undefined) {
        return false;
    }
    if (next.row !== node.row || next.col !== node.col) {
        patches.push({
            start: node.range.start,
            end: node.range.end,
            replacement: formatCellAtom(next),
        });
    }
    return true;
}

function pushRowPatch(
    patches: SpanPatch[],
    node: RowRef,
    rowOffset: number,
    maxRow: number,
    overflow: ShiftOverflowMode,
): boolean {
    const next = shiftRowAtom(node, rowOffset, maxRow, overflow);
    if (next === undefined) {
        return false;
    }
    if (next.row !== node.row) {
        patches.push({
            start: node.range.start,
            end: node.range.end,
            replacement: formatRowAtom(next),
        });
    }
    return true;
}

function pushColPatch(
    patches: SpanPatch[],
    node: ColRef,
    colOffset: number,
    maxCol: number,
    overflow: ShiftOverflowMode,
): boolean {
    const next = shiftColAtom(node, colOffset, maxCol, overflow);
    if (next === undefined) {
        return false;
    }
    if (next.col !== node.col) {
        patches.push({
            start: node.range.start,
            end: node.range.end,
            replacement: formatColAtom(next),
        });
    }
    return true;
}

function collectShiftPatches(
    root: FormulaExpr,
    rowOffset: number,
    colOffset: number,
    maxRow: number,
    maxCol: number,
    overflow: ShiftOverflowMode,
): readonly SpanPatch[] {
    const patches: SpanPatch[] = [];
    // 显式栈前序遍历：右子树先入栈，保证按源码从左到右收集不重叠区间，避免超长平铺链爆栈
    const stack: FormulaExpr[] = [root];

    while (stack.length > 0) {
        const node = stack.pop();
        if (node === undefined) {
            break;
        }

        switch (node.type) {
            case 'CellRef': {
                if (!pushCellPatch(patches, node, rowOffset, colOffset, maxRow, maxCol, overflow)) {
                    patches.push({
                        start: node.range.start,
                        end: node.range.end,
                        replacement: '#REF!',
                    });
                }
                break;
            }
            case 'RowRef': {
                if (!pushRowPatch(patches, node, rowOffset, maxRow, overflow)) {
                    patches.push({
                        start: node.range.start,
                        end: node.range.end,
                        replacement: '#REF!',
                    });
                }
                break;
            }
            case 'ColRef': {
                if (!pushColPatch(patches, node, colOffset, maxCol, overflow)) {
                    patches.push({
                        start: node.range.start,
                        end: node.range.end,
                        replacement: '#REF!',
                    });
                }
                break;
            }
            case 'BinaryExpr': {
                if (node.op === ':') {
                    const { left, right } = node;
                    if (left.type === 'CellRef' && right.type === 'CellRef') {
                        const before = patches.length;
                        const okLeft = pushCellPatch(
                            patches,
                            left,
                            rowOffset,
                            colOffset,
                            maxRow,
                            maxCol,
                            overflow,
                        );
                        const okRight =
                            okLeft &&
                            pushCellPatch(
                                patches,
                                right,
                                rowOffset,
                                colOffset,
                                maxRow,
                                maxCol,
                                overflow,
                            );
                        if (!okLeft || !okRight) {
                            patches.length = before;
                            patches.push({
                                start: node.range.start,
                                end: node.range.end,
                                replacement: '#REF!',
                            });
                        }
                        break;
                    }
                    if (left.type === 'RowRef' && right.type === 'RowRef') {
                        const before = patches.length;
                        const okLeft = pushRowPatch(patches, left, rowOffset, maxRow, overflow);
                        const okRight =
                            okLeft && pushRowPatch(patches, right, rowOffset, maxRow, overflow);
                        if (!okLeft || !okRight) {
                            patches.length = before;
                            patches.push({
                                start: node.range.start,
                                end: node.range.end,
                                replacement: '#REF!',
                            });
                        }
                        break;
                    }
                    if (left.type === 'ColRef' && right.type === 'ColRef') {
                        const before = patches.length;
                        const okLeft = pushColPatch(patches, left, colOffset, maxCol, overflow);
                        const okRight =
                            okLeft && pushColPatch(patches, right, colOffset, maxCol, overflow);
                        if (!okLeft || !okRight) {
                            patches.length = before;
                            patches.push({
                                start: node.range.start,
                                end: node.range.end,
                                replacement: '#REF!',
                            });
                        }
                        break;
                    }
                }
                stack.push(node.right, node.left);
                break;
            }
            case 'ScopedRef': {
                // 保留 prefixRange 原文，仅偏移/退化 target（如 Sheet2!A1:B2 -> Sheet2!#REF!）
                stack.push(node.target);
                break;
            }
            case 'UnaryExpr':
            case 'PostfixExpr': {
                stack.push(node.operand);
                break;
            }
            case 'CallExpr': {
                for (let i = node.args.length - 1; i >= 0; i -= 1) {
                    const arg = node.args[i];
                    if (arg !== undefined) {
                        stack.push(arg);
                    }
                }
                // 常规 NameRef 被调方不可偏移；高阶调用 callee（如 LAMBDA(...)(5)）需遍历其内部引用
                if (node.callee.type !== 'NameRef') {
                    stack.push(node.callee);
                }
                break;
            }
            case 'GroupExpr': {
                stack.push(node.expr);
                break;
            }
            case 'NumberLiteral':
            case 'StringLiteral':
            case 'BooleanLiteral':
            case 'ErrorLiteral':
            case 'ArrayLiteral':
            case 'NameRef':
            case 'StructuredRef':
            case 'MissingArg': {
                break;
            }
        }
    }

    return patches;
}

function applyPatches(source: string, patches: readonly SpanPatch[]): string {
    if (patches.length === 0) {
        return source;
    }
    let out = '';
    let cursor = 0;
    for (const patch of patches) {
        out += source.slice(cursor, patch.start) + patch.replacement;
        cursor = patch.end;
    }
    out += source.slice(cursor);
    return out;
}

/**
 * 按安全整数 `(rowOffset, colOffset)` 无损偏移公式中的相对引用（非安全整数抛 `RangeError`）。
 *
 * - `(0, 0)` 完成解析校验后原样返回 `source`；
 * - 非零偏移仅替换坐标发生变动或越界坍缩的区间，其余文本（含空白、括号、函数名大小写及完全锁定引用）逐字符保留；
 * - 静态区域（`A1:B2`、`1:3`、`A:C`）任一端点越界整体坍缩为 `#REF!`，跨表/3D 前缀原样保留（`Sheet2!#REF!`）。
 * @public
 */
export function shiftFormula(
    source: string,
    rowOffset: number,
    colOffset: number,
    options?: ShiftFormulaOptions,
): string {
    assertSafeIntegerOffset('rowOffset', rowOffset);
    assertSafeIntegerOffset('colOffset', colOffset);
    const overflow = options?.overflow ?? 'ref';
    if (overflow !== 'ref' && overflow !== 'wrap') {
        throw new RangeError(`overflow must be 'ref' or 'wrap', got ${String(overflow)}`);
    }

    const ast = parseFormula(source, options);
    if (rowOffset === 0 && colOffset === 0) {
        return source;
    }

    const maxRow = options?.maxRow ?? DEFAULT_MAX_ROW;
    const maxCol = options?.maxCol ?? DEFAULT_MAX_COL;
    const patches = collectShiftPatches(ast, rowOffset, colOffset, maxRow, maxCol, overflow);
    return applyPatches(source, patches);
}
