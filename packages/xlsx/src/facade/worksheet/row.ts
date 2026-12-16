import type { Row } from '../../parts/worksheet/index.js';
import type { FDeclaredStyle } from '../style.js';
import type { WorksheetFacadeHost } from './entities.js';
import type { FWorksheet } from './index.js';

/**
 * 工作表行的只读句柄，坐标从 1 开始。
 * @public
 */
export class FRow {
    private readonly host: WorksheetFacadeHost;
    readonly worksheet: FWorksheet;
    readonly row: number;
    readonly partModel: Row | undefined;
    readonly exists: boolean;
    readonly height: number | undefined;
    readonly hidden: boolean | undefined;

    /** @internal */
    constructor(host: WorksheetFacadeHost, row: number, partModel: Row | undefined) {
        this.host = host;
        this.worksheet = host.worksheet;
        this.row = row;
        this.partModel = partModel;
        this.exists = partModel !== undefined;
        this.height = partModel?.ht;
        this.hidden = partModel?.hidden;
    }

    /** 查询自身显式引用的样式，省略索引时返回 undefined。 */
    declaredStyle(): FDeclaredStyle | undefined {
        return this.host.resolveDeclaredStyle(this.partModel?.s);
    }
}
