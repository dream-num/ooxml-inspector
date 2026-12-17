import type { Part } from '@ooxml-inspector/opc';

import { formatCellRef, parseCellRange, parseSqref, rangeContains } from '../../common/cell-ref.js';
import type { CellRange } from '../../common/cell-ref.js';
import { isOfficeRelType } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import type { CommentsPart, SheetComment } from '../../parts/comments/index.js';
import type { Person } from '../../parts/persons/index.js';
import { richTextToPlainText } from '../../parts/shared/rich-text.js';
import { parseTablePart } from '../../parts/table/index.js';
import type { TablePart } from '../../parts/table/index.js';
import type { ThreadedCommentsPart } from '../../parts/threaded-comments/index.js';
import type {
    ConditionalFormatting,
    DataValidation,
    WorksheetPart,
} from '../../parts/worksheet/index.js';
import { normalizeName } from '../shared/name-match.js';
import type { FComment, FHyperlink, FThreadedComment, WorksheetFacadeHost } from './entities.js';
import { FRange } from './range.js';

interface IndexedRange<T> {
    readonly range: CellRange;
    readonly item: T;
}

interface IndexedSqref<T> {
    readonly ranges: readonly CellRange[];
    readonly item: T;
}

/**
 * 工作表表内实体（表格、超链接、传统批注、线程批注、数据验证、条件格式）的按需懒加载与坐标反查索引。
 * @internal
 */
export class WorksheetEntityIndex {
    private readonly rawPart: Part;
    private readonly rawWorksheet: WorksheetPart;
    private readonly host: WorksheetFacadeHost;
    private readonly loadCommentsPart: () => CommentsPart | undefined;
    private readonly loadThreadedCommentsPart: () => ThreadedCommentsPart | undefined;
    private readonly getPerson: (id: string) => Person | undefined;

    private cachedTableParts: readonly TablePart[] | undefined;
    private cachedTableByLowerName: ReadonlyMap<string, TablePart> | undefined;
    private cachedIndexedTables: readonly IndexedRange<TablePart>[] | undefined;

    private cachedHyperlinks: readonly FHyperlink[] | undefined;
    private cachedIndexedHyperlinks: readonly IndexedRange<FHyperlink>[] | undefined;

    private cachedComments: readonly FComment[] | undefined;
    private commentsByRef: ReadonlyMap<string, SheetComment> | undefined;
    private resolvedComments: Map<SheetComment, FComment> | undefined;

    private cachedThreadedComments: readonly FThreadedComment[] | undefined;
    private cachedThreadedByCellKey: ReadonlyMap<string, readonly FThreadedComment[]> | undefined;
    private cachedIndexedThreadedComments: readonly IndexedRange<FThreadedComment>[] | undefined;

    private cachedIndexedDataValidations: readonly IndexedSqref<DataValidation>[] | undefined;
    private cachedIndexedConditionalFormattings:
        | readonly IndexedSqref<ConditionalFormatting>[]
        | undefined;

    constructor(
        rawPart: Part,
        rawWorksheet: WorksheetPart,
        host: WorksheetFacadeHost,
        loadCommentsPart: () => CommentsPart | undefined,
        loadThreadedCommentsPart: () => ThreadedCommentsPart | undefined,
        getPerson: (id: string) => Person | undefined,
    ) {
        this.rawPart = rawPart;
        this.rawWorksheet = rawWorksheet;
        this.host = host;
        this.loadCommentsPart = loadCommentsPart;
        this.loadThreadedCommentsPart = loadThreadedCommentsPart;
        this.getPerson = getPerson;
    }

    tables(): readonly TablePart[] {
        return this.loadTables();
    }

    tableByName(name: string): TablePart | undefined {
        this.loadTables();
        return this.cachedTableByLowerName?.get(normalizeName(name));
    }

    findTableAt(row: number, col: number): TablePart | undefined {
        this.loadTables();
        for (const entry of this.cachedIndexedTables ?? []) {
            if (rangeContains(entry.range, row, col)) {
                return entry.item;
            }
        }
        return undefined;
    }

    hyperlinks(): readonly FHyperlink[] {
        this.ensureHyperlinksLoaded();
        return this.cachedHyperlinks ?? [];
    }

    findHyperlinkAt(row: number, col: number): FHyperlink | undefined {
        this.ensureHyperlinksLoaded();
        for (const entry of this.cachedIndexedHyperlinks ?? []) {
            if (rangeContains(entry.range, row, col)) {
                return entry.item;
            }
        }
        return undefined;
    }

    comments(): readonly FComment[] {
        if (this.cachedComments === undefined) {
            const part = this.loadCommentsPart();
            this.cachedComments = part
                ? part.commentList.map((comment) => this.resolveComment(part, comment))
                : [];
        }
        return this.cachedComments;
    }

    findCommentAt(row: number, col: number): FComment | undefined {
        const part = this.loadCommentsPart();
        if (!part) return undefined;
        if (!this.commentsByRef) {
            const byRef = new Map<string, SheetComment>();
            for (const comment of part.commentList) {
                if (!byRef.has(comment.ref)) byRef.set(comment.ref, comment);
            }
            this.commentsByRef = byRef;
        }
        const comment = this.commentsByRef.get(formatCellRef(row, col));
        return comment && this.resolveComment(part, comment);
    }

    threadedComments(): readonly FThreadedComment[] {
        this.ensureThreadedCommentsLoaded();
        return this.cachedThreadedComments ?? [];
    }

    findThreadedCommentsAt(row: number, col: number): readonly FThreadedComment[] {
        this.ensureThreadedCommentsLoaded();
        if (this.cachedThreadedByCellKey !== undefined) {
            return this.cachedThreadedByCellKey.get(cellCoordKey(row, col)) ?? [];
        }
        const out: FThreadedComment[] = [];
        for (const entry of this.cachedIndexedThreadedComments ?? []) {
            if (rangeContains(entry.range, row, col)) {
                out.push(entry.item);
            }
        }
        return out;
    }

    findDataValidationsAt(row: number, col: number): readonly DataValidation[] {
        if (this.cachedIndexedDataValidations === undefined) {
            const indexed: IndexedSqref<DataValidation>[] = [];
            for (const dv of this.rawWorksheet.dataValidations?.dataValidations ?? []) {
                const ranges = parseSqref(dv.sqref);
                if (ranges !== undefined) {
                    indexed.push({ ranges, item: dv });
                }
            }
            this.cachedIndexedDataValidations = indexed;
        }
        const out: DataValidation[] = [];
        for (const entry of this.cachedIndexedDataValidations) {
            if (entry.ranges.some((r) => rangeContains(r, row, col))) {
                out.push(entry.item);
            }
        }
        return out;
    }

    findConditionalFormattingsAt(row: number, col: number): readonly ConditionalFormatting[] {
        if (this.cachedIndexedConditionalFormattings === undefined) {
            const indexed: IndexedSqref<ConditionalFormatting>[] = [];
            for (const cf of this.rawWorksheet.conditionalFormattings) {
                if (cf.sqref === undefined) {
                    continue;
                }
                const ranges = parseSqref(cf.sqref);
                if (ranges !== undefined) {
                    indexed.push({ ranges, item: cf });
                }
            }
            this.cachedIndexedConditionalFormattings = indexed;
        }
        const out: ConditionalFormatting[] = [];
        for (const entry of this.cachedIndexedConditionalFormattings) {
            if (entry.ranges.some((r) => rangeContains(r, row, col))) {
                out.push(entry.item);
            }
        }
        return out;
    }

    private loadTables(): readonly TablePart[] {
        if (this.cachedTableParts !== undefined) {
            return this.cachedTableParts;
        }
        const tables: TablePart[] = [];
        const byLowerName = new Map<string, TablePart>();
        const indexed: IndexedRange<TablePart>[] = [];
        for (const ref of this.rawWorksheet.tableParts) {
            const rel = this.rawPart.relationship(ref.rId);
            if (rel === undefined || !isOfficeRelType(rel.type, 'table')) {
                throw new XlsxError(
                    'INVALID_TABLE',
                    `Table relationship ${JSON.stringify(ref.rId)} not found or has unexpected type in ${this.rawWorksheet.path}`,
                    { path: this.rawWorksheet.path },
                );
            }
            const target = this.rawPart.resolveRel(ref.rId);
            if (target === undefined) {
                const targetPath = this.rawPart.resolveRelTarget(ref.rId);
                throw new XlsxError(
                    'INVALID_TABLE',
                    `Target part for table relationship ${JSON.stringify(ref.rId)} (${targetPath ?? rel.target}) is missing`,
                    { path: targetPath ?? this.rawWorksheet.path },
                );
            }
            const parsed = parseTablePart(target);
            tables.push(parsed);
            const displayKey = normalizeName(parsed.displayName);
            if (!byLowerName.has(displayKey)) {
                byLowerName.set(displayKey, parsed);
            }
            if (parsed.name !== undefined) {
                const nameKey = normalizeName(parsed.name);
                if (!byLowerName.has(nameKey)) {
                    byLowerName.set(nameKey, parsed);
                }
            }
            const parsedRange = parseCellRange(parsed.ref);
            if (parsedRange !== undefined) {
                indexed.push({ range: parsedRange, item: parsed });
            }
        }
        this.cachedTableParts = tables;
        this.cachedTableByLowerName = byLowerName;
        this.cachedIndexedTables = indexed;
        return tables;
    }

    private ensureHyperlinksLoaded(): void {
        if (this.cachedHyperlinks !== undefined) {
            return;
        }
        const list: FHyperlink[] = [];
        const indexed: IndexedRange<FHyperlink>[] = [];
        for (const h of this.rawWorksheet.hyperlinks) {
            const parsedRange = parseCellRange(h.ref);
            if (parsedRange === undefined) {
                throw new XlsxError(
                    'INVALID_CELL_REF',
                    `Invalid hyperlink ref ${JSON.stringify(h.ref)} in ${this.rawWorksheet.path}`,
                    { path: this.rawWorksheet.path, cellRef: h.ref },
                );
            }
            let target: string | undefined;
            if (h.rId !== undefined) {
                const rel = this.rawPart.relationship(h.rId);
                if (rel === undefined || !isOfficeRelType(rel.type, 'hyperlink')) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Hyperlink relationship ${JSON.stringify(h.rId)} not found or has unexpected type in ${this.rawWorksheet.path}`,
                        { path: this.rawWorksheet.path, cellRef: h.ref },
                    );
                }
                target =
                    rel.targetMode === 'External'
                        ? rel.target
                        : (this.rawPart.resolveRelTarget(h.rId) ?? rel.target);
            }
            const range = new FRange(
                this.host,
                parsedRange.startRow,
                parsedRange.startCol,
                parsedRange.endRow,
                parsedRange.endCol,
            );
            const item: FHyperlink = {
                ref: range.ref,
                range,
                target,
                location: h.location,
                tooltip: h.tooltip,
                display: h.display,
                partModel: h,
            };
            list.push(item);
            indexed.push({ range: parsedRange, item });
        }
        this.cachedHyperlinks = list;
        this.cachedIndexedHyperlinks = indexed;
    }

    private resolveComment(part: CommentsPart, comment: SheetComment): FComment {
        const cached = this.resolvedComments?.get(comment);
        if (cached) return cached;
        const author = part.authors[comment.authorId];
        if (author === undefined) {
            throw new XlsxError(
                'INVALID_COMMENTS',
                `Unknown authorId ${comment.authorId} for comment at ${comment.ref} in ${part.path}`,
                { path: part.path, cellRef: comment.ref },
            );
        }
        const item: FComment = {
            ref: comment.ref,
            author,
            text: richTextToPlainText(comment.text),
            richText: comment.text,
            partModel: comment,
        };
        this.resolvedComments ??= new Map();
        this.resolvedComments.set(comment, item);
        return item;
    }

    private ensureThreadedCommentsLoaded(): void {
        if (this.cachedThreadedComments !== undefined) {
            return;
        }
        const part = this.loadThreadedCommentsPart();
        if (part === undefined) {
            this.cachedThreadedComments = [];
            this.cachedThreadedByCellKey = new Map();
            this.cachedIndexedThreadedComments = [];
            return;
        }
        const list: FThreadedComment[] = [];
        const byUpperId = new Map<string, FThreadedComment>();
        for (const tc of part.threadedComments) {
            const item: FThreadedComment = {
                id: tc.id,
                parentId: tc.parentId,
                ref: tc.ref,
                createdAt: tc.dT,
                done: tc.done,
                author: tc.personId !== undefined ? this.getPerson(tc.personId) : undefined,
                text: tc.text,
                mentions: tc.mentions.map((m) => ({
                    person: this.getPerson(m.mentionpersonId),
                    mentionId: m.mentionId,
                    startIndex: m.startIndex,
                    length: m.length,
                    partModel: m,
                })),
                partModel: tc,
            };
            list.push(item);
            if (tc.id !== undefined) {
                byUpperId.set(tc.id.toUpperCase(), item);
            }
        }

        const indexed: IndexedRange<FThreadedComment>[] = [];
        const byCellKey = new Map<string, FThreadedComment[]>();
        let hasMultiCellRange = false;

        for (const item of list) {
            const effectiveRef = resolveThreadedEffectiveRef(item, byUpperId);
            if (effectiveRef === undefined) {
                continue;
            }
            const parsedRange = parseCellRange(effectiveRef);
            if (parsedRange === undefined) {
                continue;
            }
            indexed.push({ range: parsedRange, item });
            if (
                parsedRange.startRow === parsedRange.endRow &&
                parsedRange.startCol === parsedRange.endCol
            ) {
                const key = cellCoordKey(parsedRange.startRow, parsedRange.startCol);
                const bucket = byCellKey.get(key);
                if (bucket !== undefined) {
                    bucket.push(item);
                } else {
                    byCellKey.set(key, [item]);
                }
            } else {
                hasMultiCellRange = true;
            }
        }

        this.cachedThreadedComments = list;
        this.cachedThreadedByCellKey = hasMultiCellRange ? undefined : byCellKey;
        this.cachedIndexedThreadedComments = indexed;
    }
}

function cellCoordKey(row: number, col: number): string {
    return `${row}:${col}`;
}

function resolveThreadedEffectiveRef(
    item: FThreadedComment,
    byUpperId: ReadonlyMap<string, FThreadedComment>,
): string | undefined {
    if (item.ref !== undefined) {
        return item.ref;
    }
    let currentParentId = item.parentId;
    const visited = new Set<string>();
    if (item.id !== undefined) {
        visited.add(item.id.toUpperCase());
    }
    while (currentParentId !== undefined) {
        const key = currentParentId.toUpperCase();
        if (visited.has(key)) {
            return undefined;
        }
        visited.add(key);
        const parent = byUpperId.get(key);
        if (parent === undefined) {
            return undefined;
        }
        if (parent.ref !== undefined) {
            return parent.ref;
        }
        currentParentId = parent.parentId;
    }
    return undefined;
}
