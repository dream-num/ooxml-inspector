import type { RichText } from '../../parts/shared/rich-text.js';
import type { TablePart } from '../../parts/table/index.js';
import type { Cell } from '../../parts/worksheet/index.js';
import type { FDeclaredStyle, FStyle } from '../style.js';
import { selectCellStyleIndex } from './cell-style.js';
import type { CellValue, CellValueType, ResolvedCellValue } from './cell-value.js';
import type { FConditionalFormatting } from './conditional-formatting.js';
import type { FDataValidation } from './data-validation.js';
import type { FComment, FHyperlink, FThreadedComment, WorksheetFacadeHost } from './entities.js';
import type { FFormula } from './formula.js';
import type { FWorksheet } from './index.js';
import type { FRange } from './range.js';
import type { FRichValue } from './rich-value.js';

const EMPTY_RESOLVED: ResolvedCellValue = { value: null, valueType: 'empty' };

/**
 * 单个单元格的轻量只读门面句柄（按需创建，不修改或污染底层工作表）。
 * 即使 XML `<sheetData>` 中不存在对应 `<c>`（`exists === false`），仍可正常查询合并区域、超链接、批注、数据验证与条件格式。
 * @public
 */
export class FCell {
    private readonly host: WorksheetFacadeHost;
    private resolvedCache: ResolvedCellValue | undefined;
    private richTextLoaded = false;
    private richTextCache: RichText | undefined;
    private formulaLoaded = false;
    private formulaCache: FFormula | undefined;

    /** 所属工作表门面。 */
    readonly worksheet: FWorksheet;
    /** 规范化大写 A1 坐标（如 `'A1'`）。 */
    readonly ref: string;
    /** 1-based 行号。 */
    readonly row: number;
    /** 1-based 列号。 */
    readonly col: number;
    /** XML `<sheetData>` 中是否实际存在该 `<c>` 元素。 */
    readonly exists: boolean;
    /** 对应的 1:1 OOXML `<c>` 只读模型（XML 缺失该单元格时为 `undefined`）。 */
    readonly partModel: Cell | undefined;

    /** @internal */
    constructor(
        host: WorksheetFacadeHost,
        ref: string,
        row: number,
        col: number,
        partModel: Cell | undefined,
    ) {
        this.host = host;
        this.worksheet = host.worksheet;
        this.ref = ref;
        this.row = row;
        this.col = col;
        this.partModel = partModel;
        this.exists = partModel !== undefined;
    }

    /** 查询自身显式引用的样式，省略索引时返回 undefined。 */
    declaredStyle(): FDeclaredStyle | undefined {
        return this.host.resolveDeclaredStyle(this.partModel?.s);
    }

    /** 查询坐标的基础样式。隐式默认没有对应 XF 时返回 undefined。 */
    style(): FStyle | undefined {
        return this.host.resolveCellStyle(selectCellStyleIndex(this));
    }

    /** 跨 Part 解析后的语义值。日期按工作簿日期系统转为 Excel 序列号，空单元格或无缓存值时返回 `null`。 */
    get value(): CellValue {
        return this.getResolved().value;
    }

    /** 跨 Part 解析后的语义值类型。日期序列号为 `'number'`，早于日期系统起点的日期为 `'error'`。 */
    get valueType(): CellValueType {
        return this.getResolved().valueType;
    }

    /**
     * 按需通过值元数据查询富值。缺失格、vm 省略或为 0、没有 XLRICHVALUE 记录时返回 undefined。
     * 元数据引用无效时抛出 INVALID_METADATA，富值数据或结构引用无效时抛出 INVALID_RICH_VALUE。
     * 本地图片经返回值的 imagePart() 单独解引用，不改变 value 和 valueType。
     */
    richValue(): FRichValue | undefined {
        const vm = this.partModel?.vm;
        if (vm === undefined || vm === 0) return undefined;
        return this.host.resolveRichValue(vm, this.ref, this.host.path);
    }

    /**
     * 查询单元格公式语义视图（按需展开共享公式 `si`、反查数组/模拟运算表范围归属、解引用动态数组元数据）。
     * 即使 XML `<sheetData>` 中不存在对应 `<c>`（`exists === false`），若坐标落在数组或模拟运算表覆盖范围内仍可正常命中。
     */
    formula(): FFormula | undefined {
        if (!this.formulaLoaded) {
            this.formulaCache = this.host.resolveCellFormula(this.row, this.col, this.partModel);
            this.formulaLoaded = true;
        }
        return this.formulaCache;
    }

    /**
     * 单元格对应的忠实富文本模型（保留 `<r>/<rPr>` 与 `<rPh>`）：
     * - `t="s"` 且存在有效索引时返回 `sharedStrings.si[index]`；
     * - `t="inlineStr"` 时返回 `partModel.is`；
     * - 其余单元格类型或空单元格返回 `undefined`。
     */
    get richText(): RichText | undefined {
        if (!this.richTextLoaded) {
            this.richTextCache =
                this.partModel !== undefined
                    ? this.host.resolveCellRichText(this.partModel)
                    : undefined;
            this.richTextLoaded = true;
        }
        return this.richTextCache;
    }

    /** 查找覆盖当前单元格的合并区域（未处于合并区域内时返回 `undefined`）。 */
    mergedRange(): FRange | undefined {
        return this.host.findMergedRange(this.row, this.col);
    }

    /** 查找覆盖当前单元格的超链接（未命中时返回 `undefined`）。 */
    hyperlink(): FHyperlink | undefined {
        return this.host.findHyperlink(this.row, this.col);
    }

    /** 查找覆盖当前单元格的传统批注（未命中时返回 `undefined`）。 */
    comment(): FComment | undefined {
        return this.host.findComment(this.row, this.col);
    }

    /** 查找关联到当前单元格的全部线程批注与回复（按文档顺序；无命中时返回空数组）。 */
    threadedComments(): readonly FThreadedComment[] {
        return this.host.findThreadedComments(this.row, this.col);
    }

    /** 查找范围覆盖当前单元格的表格（未命中时返回 `undefined`）。 */
    table(): TablePart | undefined {
        return this.host.findTable(this.row, this.col);
    }

    /** 查找 `sqref` 覆盖当前单元格的全部标准与 x14 数据验证规则（无命中时返回空数组）。 */
    dataValidations(): readonly FDataValidation[] {
        return this.host.findDataValidations(this.row, this.col);
    }

    /** 查找 `sqref` 覆盖当前单元格的全部条件格式块（无命中时返回空数组）。 */
    conditionalFormattings(): readonly FConditionalFormatting[] {
        return this.host.findConditionalFormattings(this.row, this.col);
    }

    private getResolved(): ResolvedCellValue {
        if (this.resolvedCache === undefined) {
            this.resolvedCache =
                this.partModel !== undefined
                    ? this.host.resolveCellValue(this.partModel)
                    : EMPTY_RESOLVED;
        }
        return this.resolvedCache;
    }
}
