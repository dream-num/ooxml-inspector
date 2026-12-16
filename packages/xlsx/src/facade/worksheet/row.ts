import type { Row } from '../../parts/worksheet/index.js';
import type { FWorksheet } from './index.js';

/**
 * 工作表行的只读句柄，坐标从 1 开始。
 * @public
 */
export class FRow {
    readonly worksheet: FWorksheet;
    readonly row: number;
    readonly partModel: Row | undefined;
    readonly exists: boolean;
    readonly height: number | undefined;
    readonly hidden: boolean | undefined;

    /** @internal */
    constructor(worksheet: FWorksheet, row: number, partModel: Row | undefined) {
        this.worksheet = worksheet;
        this.row = row;
        this.partModel = partModel;
        this.exists = partModel !== undefined;
        this.height = partModel?.ht;
        this.hidden = partModel?.hidden;
    }
}
