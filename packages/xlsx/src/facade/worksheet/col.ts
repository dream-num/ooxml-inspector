import type { Col } from '../../parts/worksheet/index.js';
import type { FDeclaredStyle } from '../style.js';
import type { WorksheetFacadeHost } from './entities.js';
import type { FWorksheet } from './index.js';

/**
 * 工作表列的只读句柄，坐标从 1 开始。
 * @public
 */
export class FCol {
    private readonly host: WorksheetFacadeHost;
    readonly worksheet: FWorksheet;
    readonly col: number;
    /** 文档顺序中最后一条覆盖该列的声明，可由多列共享。 */
    readonly partModel: Col | undefined;
    readonly exists: boolean;
    readonly width: number | undefined;
    readonly hidden: boolean | undefined;

    /** @internal */
    constructor(host: WorksheetFacadeHost, col: number, partModel: Col | undefined) {
        this.host = host;
        this.worksheet = host.worksheet;
        this.col = col;
        this.partModel = partModel;
        this.exists = partModel !== undefined;
        this.width = partModel?.width;
        this.hidden = partModel?.hidden;
    }

    /** 查询自身显式引用的样式，省略索引时返回 undefined。 */
    declaredStyle(): FDeclaredStyle | undefined {
        return this.host.resolveDeclaredStyle(this.partModel?.style);
    }
}
