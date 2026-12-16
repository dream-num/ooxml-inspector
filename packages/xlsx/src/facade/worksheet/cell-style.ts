import type { FCell } from './cell.js';

/** 选中记录后即停止。省略索引返回 undefined，交给样式表查询区分隐式默认与显式 0。 */
export function selectCellStyleIndex(cell: FCell): number | undefined {
    if (cell.partModel) return cell.partModel.s;

    const sheet = cell.worksheet.parts.worksheet;
    const row = sheet.rows.get(cell.row);
    if (row?.customFormat) return row.s;

    // 交叠时按最后一条覆盖记录选择，包括该记录未写 style 的情况。
    return sheet.cols.findLast((col) => col.min <= cell.col && cell.col <= col.max)?.style;
}
