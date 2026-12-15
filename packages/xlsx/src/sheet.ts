import type { Part } from '@ooxml-inspector/opc';
import { XmlDocument } from '@ooxml-inspector/xml';

import { normalizeCellRef } from './common/cell-ref.js';
import { parseWorksheet } from './features/worksheet/index.js';
import type {
    Cell,
    Col,
    MergeCell,
    Row,
    SheetDimension,
    SheetFormatPr,
} from './features/worksheet/index.js';

/**
 * 工作表可见状态（ECMA-376 Part 1 §18.18.68 `ST_SheetState`）。
 * @public
 */
export type SheetState = 'visible' | 'hidden' | 'veryHidden';

/**
 * 电子表格中的单张普通工作表；构造时一次性解析工作表 XML 与全部表级属性及稀疏行列单元格。
 * @public
 */
export class Sheet {
    private readonly rowsByIndex: ReadonlyMap<number, Row>;
    private readonly _cells: readonly Cell[];
    private readonly cellsByRef: ReadonlyMap<string, Cell>;

    /** 工作表标签名（`<sheet name="...">`）。 */
    readonly name: string;
    /** 工作簿内唯一数字标识（`<sheet sheetId="...">`）。 */
    readonly sheetId: number;
    /** 可见状态（省略时默认为 `'visible'`）。 */
    readonly state: SheetState;
    /** 对应工作表 Part 的规范化 OPC 路径（如 `'/xl/worksheets/sheet1.xml'`）。 */
    readonly path: string;
    /** 底层 OPC `Part`。 */
    readonly rawPart: Part;
    /** 工作表底层 `XmlDocument`。 */
    readonly rawXml: XmlDocument;
    /** 工作表 XML 声明的使用范围（`<dimension>`，省略时为 `undefined`）。 */
    readonly dimension: SheetDimension | undefined;
    /** 工作表全局默认布局属性（`<sheetFormatPr>`，省略时为 `undefined`）。 */
    readonly sheetFormatPr: SheetFormatPr | undefined;
    /** 工作表列定义列表（汇总全部 `<cols>` 块内的 `<col>`，按文档顺序排列）。 */
    readonly cols: readonly Col[];
    /** 工作表稀疏行列表（`<sheetData>` 中全部 `<row>`，含不含单元格的空行）。 */
    readonly rows: readonly Row[];
    /** 工作表合并单元格列表（`<mergeCells>`，按文档顺序排列）。 */
    readonly mergeCells: readonly MergeCell[];

    /** @internal */
    constructor(
        name: string,
        sheetId: number,
        state: SheetState,
        rawPart: Part,
        sharedStrings: readonly string[],
    ) {
        this.name = name;
        this.sheetId = sheetId;
        this.state = state;
        this.path = rawPart.path;
        this.rawPart = rawPart;

        const rawXml = XmlDocument.parseBytes(rawPart.bytes());
        const parsed = parseWorksheet(rawXml, sharedStrings, rawPart.path);

        this.rawXml = rawXml;
        this.dimension = parsed.dimension;
        this.sheetFormatPr = parsed.sheetFormatPr;
        this.cols = parsed.cols;
        this.rows = parsed.rows;
        this.rowsByIndex = parsed.rowsByIndex;
        this.mergeCells = parsed.mergeCells;
        this._cells = parsed.cells;
        this.cellsByRef = parsed.cellsByRef;
    }

    /** 按 1-based 列号查找首个覆盖该列的 `<col>` 定义。 */
    col(colIndex: number): Col | undefined {
        if (!Number.isSafeInteger(colIndex) || colIndex < 1) {
            return undefined;
        }
        return this.cols.find((c) => c.min <= colIndex && colIndex <= c.max);
    }

    /** 按 1-based 行号查找 `<row>` 对象。 */
    row(rowNumber: number): Row | undefined {
        if (!Number.isSafeInteger(rowNumber) || rowNumber < 1) {
            return undefined;
        }
        return this.rowsByIndex.get(rowNumber);
    }

    /** 按 A1 坐标查找单个单元格（列字母 ASCII 大小写不敏感）。 */
    cell(ref: string): Cell | undefined {
        const normalized = normalizeCellRef(ref);
        if (normalized === undefined) {
            return undefined;
        }
        return this.cellsByRef.get(normalized);
    }

    /** 按文档顺序返回工作表中全部稀疏单元格。 */
    cells(): readonly Cell[] {
        return this._cells;
    }
}
