import { shiftFormula } from '@ooxml-inspector/formula';

import { parseCellRange, rangeContains } from '../../common/cell-ref.js';
import type { CellRange } from '../../common/cell-ref.js';
import { XlsxError } from '../../errors.js';
import type { MetadataPart } from '../../parts/metadata/index.js';
import type { Cell, CellFormula, FormulaType, WorksheetPart } from '../../parts/worksheet/index.js';
import type { WorksheetFacadeHost } from './entities.js';
import { FRange } from './range.js';

/**
 * 单元格公式只读高层语义视图（按需展开共享公式 `si`、反查数组/模拟运算表范围归属、解引用动态数组元数据）。
 * @public
 */
export interface FFormula {
    /** 规范化公式类型（沿用 OOXML `FormulaType`；区域从属格沿用主格类型，其余省略 `t` 时为 `'normal'`）。 */
    readonly type: FormulaType;
    /** 当前格生效的公式正文（移除正文前的单个 `=`）：共享公式从属格按 `si` 展开；数组非首格返回主格公式；`dataTable` 为 `undefined`。 */
    readonly text: string | undefined;
    /** 公式覆盖范围（`shared` / `array` / `dataTable` 对应主格 `ref`；`normal` 或省略 `ref` 时为 `undefined`）。 */
    readonly range: FRange | undefined;
    /** 当前格是否为主格（`normal` 恒为 `true`；`shared` / `array` / `dataTable` 首格为 `true`，从属或区域内其余格为 `false`）。 */
    readonly isMaster: boolean;
    /** 主格规范化大写 A1 坐标（`normal` 为自身 `ref`；`shared` / `array` / `dataTable` 指向主格）。 */
    readonly masterRef: string;
    /** 共享公式组索引（沿用 OOXML 属性名 `si`；非 `shared` 为 `undefined`）。 */
    readonly si: number | undefined;
    /** 是否为动态数组公式（仅 `array` 时经主格 `cm` 与 `xl/metadata.xml` 解引用 `XLDAPR` 且 `fDynamic === true`；其余为 `false`）。 */
    readonly isDynamic: boolean;
    /** 当前格自身的原始 `<f>` 模型（保留从属格的 `<f ca="1"/>`，省略 `<f>` 时为 `undefined`）。 */
    readonly partModel: CellFormula | undefined;
    /** 主格的原始 `<f>` 模型（`normal` 与主格等价于 `partModel`；从属或区域内其余格指向主格 `<f>`）。 */
    readonly masterPartModel: CellFormula;
}

// 只移除单个前导等号及其前的空格，保留孤立或重复的等号，避免掩盖语法错误。
function effectiveText(text: string | undefined): string | undefined {
    return text?.replace(/^ *=(?=[^=])/, '');
}

interface SharedGroupEntry {
    readonly masterCell: Cell;
    readonly masterFormula: CellFormula;
    readonly masterOrder: number;
    readonly parsedRange: CellRange;
    readonly range: FRange;
    duplicateMaster: boolean;
}

interface RangeFormulaEntry {
    readonly kind: 'array' | 'dataTable';
    readonly masterCell: Cell;
    readonly masterFormula: CellFormula;
    readonly parsedRange: CellRange;
    readonly range: FRange;
}

/**
 * 工作表公式索引：按需懒扫描 `<sheetData>` 建立共享公式主格表与多格数组/模拟运算表范围表，
 * 支持局部按需 fail-fast 与动态数组 `cm` 元数据缓存。
 * @internal
 */
export class WorksheetFormulaIndex {
    private readonly rawWorksheet: WorksheetPart;
    private readonly host: WorksheetFacadeHost;
    private readonly getMetadataPart: () => MetadataPart | undefined;

    private indexed = false;
    private sharedGroups = new Map<number, SharedGroupEntry>();
    private slaveOrderByCell = new Map<Cell, number>();
    private multiCellRangeEntries: RangeFormulaEntry[] = [];
    private dynamicArrayCacheByCm = new Map<number, boolean>();

    constructor(
        rawWorksheet: WorksheetPart,
        host: WorksheetFacadeHost,
        getMetadataPart: () => MetadataPart | undefined,
    ) {
        this.rawWorksheet = rawWorksheet;
        this.host = host;
        this.getMetadataPart = getMetadataPart;
    }

    resolveAt(row: number, col: number, cell: Cell | undefined): FFormula | undefined {
        const f = cell?.f;
        // Excel 可在易失性数组的从属格写出 <f ca="1"/>。
        if (
            f?.t === undefined &&
            f?.text === undefined &&
            f?.ref === undefined &&
            f?.si === undefined
        ) {
            const member = this.resolveRangeMember(row, col, f);
            if (member !== undefined) {
                return member;
            }
        }
        if (f === undefined || cell === undefined) {
            return undefined;
        }
        const type: FormulaType = f.t ?? 'normal';
        if (type === 'normal') {
            return {
                type: 'normal',
                text: effectiveText(f.text),
                range: undefined,
                isMaster: true,
                masterRef: cell.ref,
                si: undefined,
                isDynamic: false,
                partModel: f,
                masterPartModel: f,
            };
        }
        if (type === 'shared') {
            return this.resolveSharedCell(cell, f);
        }
        if (type === 'array') {
            return {
                type: 'array',
                text: effectiveText(f.text),
                range: this.buildOptionalRange(f.ref),
                isMaster: true,
                masterRef: cell.ref,
                si: undefined,
                isDynamic: this.resolveIsDynamicArray(cell),
                partModel: f,
                masterPartModel: f,
            };
        }
        return {
            type: 'dataTable',
            text: undefined,
            range: this.buildOptionalRange(f.ref),
            isMaster: true,
            masterRef: cell.ref,
            si: undefined,
            isDynamic: false,
            partModel: f,
            masterPartModel: f,
        };
    }

    private resolveRangeMember(
        row: number,
        col: number,
        f: CellFormula | undefined,
    ): FFormula | undefined {
        this.ensureIndexed();
        for (const entry of this.multiCellRangeEntries) {
            if (!rangeContains(entry.parsedRange, row, col)) {
                continue;
            }
            return {
                type: entry.kind,
                text: entry.kind === 'array' ? effectiveText(entry.masterFormula.text) : undefined,
                range: entry.range,
                isMaster: false,
                masterRef: entry.masterCell.ref,
                si: undefined,
                isDynamic: entry.kind === 'array' && this.resolveIsDynamicArray(entry.masterCell),
                partModel: f,
                masterPartModel: entry.masterFormula,
            };
        }
        return undefined;
    }

    private resolveSharedCell(cell: Cell, f: CellFormula): FFormula {
        const path = this.host.path;
        if (f.si === undefined) {
            throw new XlsxError(
                'INVALID_FORMULA',
                `Shared formula at ${cell.ref} is missing required si attribute in ${path}`,
                { path, cellRef: cell.ref },
            );
        }

        this.ensureIndexed();
        const group = this.sharedGroups.get(f.si);
        if (group === undefined) {
            throw new XlsxError(
                'INVALID_FORMULA',
                `Shared formula at ${cell.ref} references missing master for si=${f.si} in ${path}`,
                { path, cellRef: cell.ref },
            );
        }
        if (group.duplicateMaster) {
            throw new XlsxError(
                'INVALID_FORMULA',
                `Duplicate shared formula master for si=${f.si} in ${path}`,
                { path, cellRef: cell.ref },
            );
        }
        const masterText = effectiveText(group.masterFormula.text);
        if (masterText === undefined) {
            throw new XlsxError(
                'INVALID_FORMULA',
                `Shared formula master at ${group.masterCell.ref} (si=${f.si}) is missing formula text in ${path}`,
                { path, cellRef: cell.ref },
            );
        }

        if (!rangeContains(group.parsedRange, group.masterCell.row, group.masterCell.col)) {
            throw new XlsxError(
                'INVALID_FORMULA',
                `Shared formula master at ${group.masterCell.ref} (si=${f.si}) lies outside its ref ${group.range.ref} in ${path}`,
                { path, cellRef: cell.ref },
            );
        }

        if (cell === group.masterCell) {
            return {
                type: 'shared',
                text: masterText,
                range: group.range,
                isMaster: true,
                masterRef: group.masterCell.ref,
                si: f.si,
                isDynamic: false,
                partModel: f,
                masterPartModel: group.masterFormula,
            };
        }

        const slaveOrder = this.slaveOrderByCell.get(cell);
        if (slaveOrder === undefined || slaveOrder < group.masterOrder) {
            throw new XlsxError(
                'INVALID_FORMULA',
                `Shared formula cell ${cell.ref} (si=${f.si}) appears before its master ${group.masterCell.ref} in ${path}`,
                { path, cellRef: cell.ref },
            );
        }
        if (!rangeContains(group.parsedRange, cell.row, cell.col)) {
            throw new XlsxError(
                'INVALID_FORMULA',
                `Shared formula cell ${cell.ref} (si=${f.si}) lies outside master ref ${group.range.ref} in ${path}`,
                { path, cellRef: cell.ref },
            );
        }

        let shifted: string;
        try {
            shifted = shiftFormula(
                masterText,
                cell.row - group.masterCell.row,
                cell.col - group.masterCell.col,
                { overflow: 'wrap' },
            );
        } catch (err) {
            throw new XlsxError(
                'INVALID_FORMULA',
                `Failed to expand shared formula (si=${f.si}) from ${group.masterCell.ref} to ${cell.ref}: ${err instanceof Error ? err.message : String(err)}`,
                { path, cellRef: cell.ref, cause: err },
            );
        }

        return {
            type: 'shared',
            text: shifted,
            range: group.range,
            isMaster: false,
            masterRef: group.masterCell.ref,
            si: f.si,
            isDynamic: false,
            partModel: f,
            masterPartModel: group.masterFormula,
        };
    }

    private ensureIndexed(): void {
        if (this.indexed) {
            return;
        }
        const sharedGroups = new Map<number, SharedGroupEntry>();
        const slaveOrderByCell = new Map<Cell, number>();
        const multiCellRangeEntries: RangeFormulaEntry[] = [];
        let docOrder = 0;

        for (const row of this.rawWorksheet.rows.values()) {
            for (const cell of row.cells.values()) {
                docOrder += 1;
                const f = cell.f;
                if (f === undefined) {
                    continue;
                }
                if (f.t === 'shared') {
                    if (f.si === undefined) {
                        continue;
                    }
                    if (f.ref !== undefined) {
                        const existing = sharedGroups.get(f.si);
                        if (existing !== undefined) {
                            existing.duplicateMaster = true;
                        } else {
                            const parsedRange = parseCellRange(f.ref);
                            if (parsedRange !== undefined) {
                                sharedGroups.set(f.si, {
                                    masterCell: cell,
                                    masterFormula: f,
                                    masterOrder: docOrder,
                                    parsedRange,
                                    range: new FRange(
                                        this.host,
                                        parsedRange.startRow,
                                        parsedRange.startCol,
                                        parsedRange.endRow,
                                        parsedRange.endCol,
                                    ),
                                    duplicateMaster: false,
                                });
                            }
                        }
                    } else {
                        slaveOrderByCell.set(cell, docOrder);
                    }
                } else if ((f.t === 'array' || f.t === 'dataTable') && f.ref !== undefined) {
                    const parsedRange = parseCellRange(f.ref);
                    if (
                        parsedRange !== undefined &&
                        (parsedRange.startRow !== parsedRange.endRow ||
                            parsedRange.startCol !== parsedRange.endCol)
                    ) {
                        multiCellRangeEntries.push({
                            kind: f.t,
                            masterCell: cell,
                            masterFormula: f,
                            parsedRange,
                            range: new FRange(
                                this.host,
                                parsedRange.startRow,
                                parsedRange.startCol,
                                parsedRange.endRow,
                                parsedRange.endCol,
                            ),
                        });
                    }
                }
            }
        }

        this.sharedGroups = sharedGroups;
        this.slaveOrderByCell = slaveOrderByCell;
        this.multiCellRangeEntries = multiCellRangeEntries;
        this.indexed = true;
    }

    private buildOptionalRange(rawRef: string | undefined): FRange | undefined {
        if (rawRef === undefined) {
            return undefined;
        }
        const parsed = parseCellRange(rawRef);
        if (parsed === undefined) {
            return undefined;
        }
        return new FRange(
            this.host,
            parsed.startRow,
            parsed.startCol,
            parsed.endRow,
            parsed.endCol,
        );
    }

    private resolveIsDynamicArray(masterCell: Cell): boolean {
        const cm = masterCell.cm;
        if (cm === undefined || cm === 0) {
            return false;
        }
        const cached = this.dynamicArrayCacheByCm.get(cm);
        if (cached !== undefined) {
            return cached;
        }

        const meta = this.getMetadataPart();
        if (meta === undefined) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Cell ${masterCell.ref} declares cm=${cm} but workbook has no metadata part`,
                { path: this.host.path, cellRef: masterCell.ref },
            );
        }

        const block = meta.cellMetadata[cm - 1];
        if (block === undefined) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Cell metadata index cm=${cm} out of bounds (size=${meta.cellMetadata.length}) at ${masterCell.ref}`,
                { path: meta.path, cellRef: masterCell.ref },
            );
        }

        let isDynamic = false;
        for (const rc of block.rc) {
            const metaType = meta.metadataTypes[rc.t - 1];
            if (metaType === undefined) {
                throw new XlsxError(
                    'INVALID_METADATA',
                    `Metadata type index t=${rc.t} out of bounds (size=${meta.metadataTypes.length}) at ${masterCell.ref}`,
                    { path: meta.path, cellRef: masterCell.ref },
                );
            }
            if (metaType.name !== 'XLDAPR') {
                continue;
            }
            const future = meta.futureMetadata.find((entry) => entry.name === 'XLDAPR');
            const futureBlock = future?.bk[rc.v];
            if (futureBlock === undefined) {
                throw new XlsxError(
                    'INVALID_METADATA',
                    `Future metadata index v=${rc.v} out of bounds for XLDAPR at ${masterCell.ref}`,
                    { path: meta.path, cellRef: masterCell.ref },
                );
            }
            if (!isDynamic) {
                for (const ext of futureBlock.extLst) {
                    if (ext.type === 'dynamicArrayProperties' && ext.fDynamic === true) {
                        isDynamic = true;
                        break;
                    }
                }
            }
        }

        this.dynamicArrayCacheByCm.set(cm, isDynamic);
        return isDynamic;
    }
}
