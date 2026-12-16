import type { Col } from '../../parts/worksheet/index.js';
import type { FWorksheet } from './index.js';

/**
 * 工作表列的只读句柄，坐标从 1 开始。
 * @public
 */
export class FCol {
    readonly worksheet: FWorksheet;
    readonly col: number;
    /** 首个覆盖该列的声明，可由多列共享。 */
    readonly partModel: Col | undefined;
    readonly exists: boolean;
    readonly width: number | undefined;
    readonly hidden: boolean | undefined;

    /** @internal */
    constructor(worksheet: FWorksheet, col: number, partModel: Col | undefined) {
        this.worksheet = worksheet;
        this.col = col;
        this.partModel = partModel;
        this.exists = partModel !== undefined;
        this.width = partModel?.width;
        this.hidden = partModel?.hidden;
    }
}
