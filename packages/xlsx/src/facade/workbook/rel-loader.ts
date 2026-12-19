import {
    DrawingMlError,
    parseChartColorStylePart,
    parseChartExPart,
    parseChartPart,
    parseChartStylePart,
} from '@ooxml-inspector/drawingml';
import type {
    ChartColorStylePart,
    ChartExPart,
    ChartPart,
    ChartStylePart,
    PartDiagnostic,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';

import { OFFICE_REL_NS, isOfficeRelType } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { parseCommentsPart } from '../../parts/comments/index.js';
import type { CommentsPart } from '../../parts/comments/index.js';
import { parseDrawingPartWithVariant } from '../../parts/drawing/index.js';
import type { DrawingAnchorEntry, DrawingObject, DrawingPart } from '../../parts/drawing/index.js';
import { parseExternalLinkPart } from '../../parts/external-links/index.js';
import type { ExternalLinkPart } from '../../parts/external-links/index.js';
import {
    type FormControlPropertiesPart,
    parseFormControlPropertiesPart,
} from '../../parts/form-control-properties/index.js';
import { parsePivotCacheDefinitionPart } from '../../parts/pivot-cache-definition/index.js';
import type { PivotCacheDefinitionPart } from '../../parts/pivot-cache-definition/index.js';
import type { PivotCacheRecordsPart } from '../../parts/pivot-cache-records/index.js';
import { parsePivotCacheRecordsPart } from '../../parts/pivot-cache-records/index.js';
import { parsePivotTablePart } from '../../parts/pivot-table/index.js';
import type { PivotTablePart } from '../../parts/pivot-table/index.js';
import { parseQueryTablePart } from '../../parts/query-table/index.js';
import type { QueryTablePart } from '../../parts/query-table/model.js';
import { parseSlicersPart } from '../../parts/slicers/index.js';
import type { SlicersPart } from '../../parts/slicers/index.js';
import { parseTablePart } from '../../parts/table/index.js';
import type { TablePart } from '../../parts/table/index.js';
import { parseThreadedCommentsPart } from '../../parts/threaded-comments/index.js';
import type { ThreadedCommentsPart } from '../../parts/threaded-comments/index.js';
import type { ExternalReferenceRef, PivotCacheRef } from '../../parts/workbook/index.js';
import type { WorksheetControlEntry, WorksheetPart } from '../../parts/worksheet/index.js';
import { createLazySingleRelPart } from '../shared/lazy-rel-part.js';

const SLICER_REL = 'http://schemas.microsoft.com/office/2007/relationships/slicer';

function controlIds(entries: readonly WorksheetControlEntry[], ids: string[]): void {
    for (const entry of entries) {
        if (entry.type === 'control') {
            ids.push(entry.rId);
        } else {
            for (const choice of entry.choices) controlIds(choice.controls, ids);
            if (entry.fallback) controlIds(entry.fallback.controls, ids);
        }
    }
}

type DiagnosticPart = {
    readonly path: string;
    readonly diagnostics: readonly PartDiagnostic[];
};

/**
 * 封装工作簿级跨 Part 关系解析与按路径复用缓存
 *（表格、查询表、透视表、表单控件属性、切片器视图、传统/线程批注、绘图、图表及其样式与配色、透视缓存定义/记录与外部链接）。
 * @internal
 */
export class WorkbookRelLoader {
    constructor(private readonly onPartLoaded?: (part: DiagnosticPart) => void) {}

    private readonly tableCacheByPath = new Map<string, TablePart>();
    private readonly pivotTablesByPath = new Map<string, PivotTablePart>();
    private readonly formControlPropertiesByPath = new Map<string, FormControlPropertiesPart>();
    private readonly queryTablesByPath = new Map<string, QueryTablePart>();
    private readonly slicersByPath = new Map<string, SlicersPart>();
    private readonly commentsByPath = new Map<string, CommentsPart>();
    private readonly threadedCommentsByPath = new Map<string, ThreadedCommentsPart>();
    private readonly drawingCacheByPath = new Map<
        string,
        { readonly drawing: DrawingPart; readonly strict: boolean }
    >();
    private readonly chartExCacheByPath = new Map<string, ChartExPart>();
    private readonly chartCacheByPath = new Map<string, ChartPart>();
    private readonly pivotDefinitionsByPath = new Map<string, PivotCacheDefinitionPart>();
    private readonly pivotRecordsByPath = new Map<string, PivotCacheRecordsPart>();
    private cachedPivotDefinitions: readonly PivotCacheDefinitionPart[] | undefined;
    private cachedExternalLinks: readonly ExternalLinkPart[] | undefined;

    private getOrParse<T extends DiagnosticPart>(
        cache: Map<string, T>,
        part: Part,
        parse: (part: Part) => T,
    ): T {
        let parsed = cache.get(part.path);
        if (parsed === undefined) {
            parsed = parse(part);
            cache.set(part.path, parsed);
            this.onPartLoaded?.(parsed);
        }
        return parsed;
    }

    /** 按 `<tableParts>` 顺序解析并按路径复用工作表关联的全部 `xl/tables/table*.xml`。 */
    resolveTablePartsForWorksheet(worksheet: WorksheetPart): readonly TablePart[] {
        return worksheet.tableParts.map(({ rId }) => {
            const target = this.resolveTableTarget(worksheet, rId);
            return this.getOrParse(this.tableCacheByPath, target, parseTablePart);
        });
    }

    private resolveTableTarget(worksheet: WorksheetPart, rId: string): Part {
        const source = worksheet.rawPart;
        const rel = source.relationship(rId);
        if (rel === undefined || !isOfficeRelType(rel.type, 'table')) {
            throw new XlsxError(
                'INVALID_TABLE',
                `Table relationship ${JSON.stringify(rId)} not found or has unexpected type in ${worksheet.path}`,
                { path: worksheet.path },
            );
        }
        const target = source.resolveRel(rId);
        if (target === undefined) {
            const targetPath = source.resolveRelTarget(rId);
            throw new XlsxError(
                'INVALID_TABLE',
                `Target part for table relationship ${JSON.stringify(rId)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? worksheet.path },
            );
        }
        return target;
    }

    /** 查询表可以直接关联工作表，也可以关联表格。后一条路径只需表格的关系文件。 */
    resolveQueryTablesForWorksheet(worksheet: WorksheetPart): readonly QueryTablePart[] {
        const parts: QueryTablePart[] = [];
        const collect = (owner: Part, isTable: boolean) => {
            let tableQueryPath: string | undefined;
            for (const rel of owner.relationships()) {
                if (!isOfficeRelType(rel.type, 'queryTable')) continue;
                const target = owner.resolveRel(rel.id);
                if (target === undefined)
                    throw new XlsxError(
                        'INVALID_QUERY_TABLE',
                        `Missing internal queryTable target for ${JSON.stringify(rel.id)} in ${owner.path}`,
                        { path: owner.resolveRelTarget(rel.id) ?? owner.path },
                    );
                if (isTable && tableQueryPath !== undefined && tableQueryPath !== target.path) {
                    throw new XlsxError(
                        'INVALID_QUERY_TABLE',
                        `Multiple query tables in ${owner.path}`,
                        { path: owner.path },
                    );
                }
                tableQueryPath = target.path;
                parts.push(this.getOrParse(this.queryTablesByPath, target, parseQueryTablePart));
            }
        };
        collect(worksheet.rawPart, false);
        for (const { rId } of worksheet.tableParts)
            collect(this.resolveTableTarget(worksheet, rId), true);
        return parts;
    }

    /** 按工作表关系顺序解析并按路径复用全部 `xl/pivotTables/pivotTable*.xml`，保留重复位置。 */
    resolvePivotTablesForPart(ownerRawPart: Part): readonly PivotTablePart[] {
        const parts: PivotTablePart[] = [];
        for (const rel of ownerRawPart.relationships()) {
            if (!isOfficeRelType(rel.type, 'pivotTable')) continue;
            const part = ownerRawPart.resolveRel(rel.id);
            if (part === undefined) {
                throw new XlsxError(
                    'INVALID_PIVOT_TABLE',
                    `Missing internal pivotTable target for ${JSON.stringify(rel.id)} in ${ownerRawPart.path}`,
                    { path: ownerRawPart.resolveRelTarget(rel.id) ?? ownerRawPart.path },
                );
            }
            parts.push(this.getOrParse(this.pivotTablesByPath, part, parsePivotTablePart));
        }
        return parts;
    }

    /** 首次查询才遍历所有显式分支，按工作表隔离引用，按目标路径共享解析结果。 */
    createFormControlPropertiesLoader(sheet: WorksheetPart) {
        let ids: string[] | undefined;
        let declared: Set<string> | undefined;
        let all: readonly FormControlPropertiesPart[] | undefined;
        const load = (id: string) => this.resolveFormControlProperties(sheet.rawPart, id);
        function read(): readonly FormControlPropertiesPart[];
        function read(rId: string): FormControlPropertiesPart | undefined;
        function read(rId?: string) {
            if (!ids) {
                ids = [];
                controlIds(sheet.controls, ids);
            }
            if (rId !== undefined) {
                declared ??= new Set(ids);
                return declared.has(rId) ? load(rId) : undefined;
            }
            if (!all) {
                const parts: FormControlPropertiesPart[] = [];
                for (const id of ids) {
                    const part = load(id);
                    if (part) parts.push(part);
                }
                all = parts;
            }
            return all;
        }
        return read;
    }

    private resolveFormControlProperties(
        source: Part,
        rId: string,
    ): FormControlPropertiesPart | undefined {
        const rel = source.relationship(rId);
        // ECMA-376 §15.2.9 的 control 和 [MS-XLSX] §2.1.1 的 ctrlProp 共用工作表声明位置。
        if (rel && isOfficeRelType(rel.type, 'control')) return undefined;
        if (rel?.type !== `${OFFICE_REL_NS}/ctrlProp` || rel.targetMode === 'External')
            throw new XlsxError(
                'INVALID_FORM_CONTROL_PROPERTIES',
                `Expected internal ctrlProp relationship ${JSON.stringify(rId)} in ${source.path}`,
                { path: source.path },
            );
        const target = source.resolveRel(rId);
        if (!target)
            throw new XlsxError(
                'INVALID_FORM_CONTROL_PROPERTIES',
                `Missing ctrlProp target for ${JSON.stringify(rId)} in ${source.path}`,
                { path: source.resolveRelTarget(rId) ?? source.path },
            );
        return this.getOrParse(
            this.formControlPropertiesByPath,
            target,
            parseFormControlPropertiesPart,
        );
    }

    /** 按工作表 `slicerList` 引用顺序解析并按路径复用全部 `xl/slicers/slicer*.xml`，保留重复位置。 */
    resolveSlicersForWorksheet(worksheet: WorksheetPart): readonly SlicersPart[] {
        const source = worksheet.rawPart;
        const refs = worksheet.extLst.flatMap((ext) =>
            ext.type === 'slicerList' ? ext.slicers : [],
        );
        return refs.map(({ rId }) => {
            const rel = source.relationship(rId);
            if (rel?.type !== SLICER_REL || rel.targetMode === 'External') {
                throw new XlsxError(
                    'INVALID_SLICERS',
                    `Expected internal slicer relationship ${JSON.stringify(rId)} in ${source.path}`,
                    { path: source.path },
                );
            }
            const target = source.resolveRel(rId);
            if (target === undefined) {
                throw new XlsxError(
                    'INVALID_SLICERS',
                    `Missing slicer target for ${JSON.stringify(rId)} in ${source.path}`,
                    { path: source.resolveRelTarget(rId) ?? source.path },
                );
            }
            return this.getOrParse(this.slicersByPath, target, parseSlicersPart);
        });
    }

    /** 按路径复用 `xl/comments*.xml` 解析结果。 */
    parseCommentsPartCached(part: Part): CommentsPart {
        return this.getOrParse(this.commentsByPath, part, parseCommentsPart);
    }

    /** 按路径复用 `xl/threadedComments/threadedComment*.xml` 解析结果。 */
    parseThreadedCommentsPartCached(part: Part): ThreadedCommentsPart {
        return this.getOrParse(this.threadedCommentsByPath, part, parseThreadedCommentsPart);
    }

    /** 按关系 ID 解析并按路径缓存 `xl/drawings/drawing*.xml`。 */
    resolveDrawingForPart(ownerRawPart: Part, rId: string): DrawingPart {
        return this.resolveDrawingWithVariantForPart(ownerRawPart, rId).drawing;
    }

    /** 按关系 ID 解析并按路径缓存 `xl/drawings/drawing*.xml` 及其 Strict/Transitional 变体标记。 */
    resolveDrawingWithVariantForPart(
        ownerRawPart: Part,
        rId: string,
    ): { readonly drawing: DrawingPart; readonly strict: boolean } {
        const rel = ownerRawPart.relationship(rId);
        if (rel === undefined || !isOfficeRelType(rel.type, 'drawing')) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Drawing relationship ${JSON.stringify(rId)} not found or has unexpected type in ${ownerRawPart.path}`,
                { path: ownerRawPart.path },
            );
        }
        const target = ownerRawPart.resolveRel(rId);
        if (target === undefined) {
            const targetPath = ownerRawPart.resolveRelTarget(rId);
            throw new XlsxError(
                'INVALID_DRAWING',
                `Target part for drawing relationship ${JSON.stringify(rId)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? ownerRawPart.path },
            );
        }
        let parsed = this.drawingCacheByPath.get(target.path);
        if (parsed === undefined) {
            parsed = parseDrawingPartWithVariant(target);
            this.drawingCacheByPath.set(target.path, parsed);
            this.onPartLoaded?.(parsed.drawing);
        }
        return parsed;
    }

    resolveChartsForDrawing(drawing: DrawingPart): readonly ChartPart[] {
        return this.resolveChartParts(drawing, 'chartRId', this.chartCacheByPath, parseChartPart);
    }

    resolveChartExParts(drawing: DrawingPart): readonly ChartExPart[] {
        return this.resolveChartParts(
            drawing,
            'chartExRId',
            this.chartExCacheByPath,
            parseChartExPart,
        );
    }

    resolveSingleChart(drawing: DrawingPart, rId: string): ChartPart {
        return this.resolveChartTarget(
            drawing,
            rId,
            'chartRId',
            this.chartCacheByPath,
            parseChartPart,
        );
    }

    resolveSingleChartEx(drawing: DrawingPart, rId: string): ChartExPart {
        return this.resolveChartTarget(
            drawing,
            rId,
            'chartExRId',
            this.chartExCacheByPath,
            parseChartExPart,
        );
    }

    readonly loadChartStyle = this.createChartStyleLoader('chartStyle', parseChartStylePart);
    readonly loadChartColorStyle = this.createChartStyleLoader(
        'chartColorStyle',
        parseChartColorStylePart,
    );

    private createChartStyleLoader<T extends DiagnosticPart>(
        relLabel: 'chartStyle' | 'chartColorStyle',
        parse: (part: Part) => T,
    ) {
        // MS-ODRAWXML §2.1.1、§2.1.2 列出 2012，Excel 原生样张使用 2011。
        const types = new Set([
            `http://schemas.microsoft.com/office/2011/relationships/${relLabel}`,
            `http://schemas.microsoft.com/office/2012/relationships/${relLabel}`,
        ]);
        const byPath = new Map<string, T>();
        const loaders = new Map<ChartPart | ChartExPart, () => T | undefined>();
        return (chart: ChartPart | ChartExPart): T | undefined => {
            if (
                this.chartCacheByPath.get(chart.path) !== chart &&
                this.chartExCacheByPath.get(chart.path) !== chart
            ) {
                throw new DrawingMlError('INVALID_CHART', 'Expected a chart from this workbook', {
                    path: chart.path,
                });
            }
            let load = loaders.get(chart);
            if (!load) {
                load = createLazySingleRelPart({
                    source: chart.rawPart,
                    ownerLabel: `Chart ${chart.path}`,
                    relLabel,
                    match: (rel) => types.has(rel.type),
                    createError: (message, path) =>
                        new DrawingMlError('INVALID_CHART', message, { path: path ?? chart.path }),
                    parse: (part) => {
                        let style = byPath.get(part.path);
                        if (!style) {
                            style = parse(part);
                            byPath.set(part.path, style);
                            this.onPartLoaded?.(style);
                        }
                        return style;
                    },
                });
                loaders.set(chart, load);
            }
            return load();
        };
    }

    private resolveChartParts<T extends DiagnosticPart>(
        drawing: DrawingPart,
        key: 'chartRId' | 'chartExRId',
        cache: Map<string, T>,
        parse: (part: Part) => T,
    ): readonly T[] {
        const chartRIds: string[] = [];
        collectAnchorChartRIds(drawing.anchors, key, chartRIds);
        return chartRIds.map((rId) => this.resolveChartTarget(drawing, rId, key, cache, parse));
    }

    private resolveChartTarget<T extends DiagnosticPart>(
        drawing: DrawingPart,
        rId: string,
        key: 'chartRId' | 'chartExRId',
        cache: Map<string, T>,
        parse: (part: Part) => T,
    ): T {
        const rel = drawing.rawPart.relationship(rId);
        if (
            !rel ||
            (key === 'chartRId'
                ? !isOfficeRelType(rel.type, 'chart')
                : rel.type !== 'http://schemas.microsoft.com/office/2014/relationships/chartEx')
        ) {
            throw new DrawingMlError(
                'INVALID_CHART',
                `Chart relationship ${JSON.stringify(rId)} not found or has unexpected type in ${drawing.path}`,
                { path: drawing.path },
            );
        }
        const target = drawing.rawPart.resolveRel(rId);
        if (target === undefined) {
            const targetPath = drawing.rawPart.resolveRelTarget(rId);
            throw new DrawingMlError(
                'INVALID_CHART',
                `Target part for chart relationship ${JSON.stringify(rId)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? drawing.path },
            );
        }
        return this.getOrParse(cache, target, parse);
    }

    loadPivotCacheDefinition(workbook: Part, rId: string): PivotCacheDefinitionPart {
        const rel = workbook.relationship(rId);
        if (
            !rel ||
            !isOfficeRelType(rel.type, 'pivotCacheDefinition') ||
            rel.targetMode === 'External'
        ) {
            throw new XlsxError(
                'INVALID_PIVOT_CACHE_DEFINITION',
                `Expected internal pivotCacheDefinition relationship ${JSON.stringify(rId)} in ${workbook.path}`,
                { path: workbook.path },
            );
        }
        const part = workbook.resolveRel(rId);
        if (!part) {
            throw new XlsxError(
                'INVALID_PIVOT_CACHE_DEFINITION',
                `Missing pivotCacheDefinition target for ${JSON.stringify(rId)}`,
                { path: workbook.resolveRelTarget(rId) ?? workbook.path },
            );
        }
        return this.getOrParse(this.pivotDefinitionsByPath, part, parsePivotCacheDefinitionPart);
    }

    loadPivotCacheDefinitions(
        workbook: Part,
        refs: readonly PivotCacheRef[],
    ): readonly PivotCacheDefinitionPart[] {
        this.cachedPivotDefinitions ??= refs.map(({ rId }) =>
            this.loadPivotCacheDefinition(workbook, rId),
        );
        return this.cachedPivotDefinitions;
    }

    loadPivotCacheRecords({
        rawPart,
        rId,
    }: PivotCacheDefinitionPart): PivotCacheRecordsPart | undefined {
        if (rId === undefined) return undefined;
        const rel = rawPart.relationship(rId);
        if (
            !rel ||
            !isOfficeRelType(rel.type, 'pivotCacheRecords') ||
            rel.targetMode === 'External'
        ) {
            throw new XlsxError(
                'INVALID_PIVOT_CACHE_RECORDS',
                `Expected internal pivotCacheRecords relationship ${JSON.stringify(rId)} in ${rawPart.path}`,
                { path: rawPart.path },
            );
        }
        const part = rawPart.resolveRel(rId);
        if (!part) {
            throw new XlsxError(
                'INVALID_PIVOT_CACHE_RECORDS',
                `Missing pivotCacheRecords target for ${JSON.stringify(rId)} in ${rawPart.path}`,
                { path: rawPart.resolveRelTarget(rId) ?? rawPart.path },
            );
        }
        return this.getOrParse(this.pivotRecordsByPath, part, parsePivotCacheRecordsPart);
    }

    /** 按 `<externalReferences>` 顺序解析并缓存工作簿级全部 `xl/externalLinks/externalLink*.xml`。 */
    loadExternalLinkParts(
        workbookRawPart: Part,
        externalReferences: readonly ExternalReferenceRef[],
    ): readonly ExternalLinkPart[] {
        if (this.cachedExternalLinks !== undefined) {
            return this.cachedExternalLinks;
        }
        const parts: ExternalLinkPart[] = [];
        const byPath = new Map<string, ExternalLinkPart>();
        for (const ref of externalReferences) {
            const rel = workbookRawPart.relationship(ref.rId);
            if (rel === undefined) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Relationship ${JSON.stringify(ref.rId)} for externalReference not found`,
                    { path: workbookRawPart.path },
                );
            }
            if (!isOfficeRelType(rel.type, 'externalLink')) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Relationship ${JSON.stringify(ref.rId)} has unexpected type ${JSON.stringify(rel.type)} (expected externalLink)`,
                    { path: workbookRawPart.path },
                );
            }
            const extPart = workbookRawPart.resolveRel(ref.rId);
            if (extPart === undefined) {
                const targetPath = workbookRawPart.resolveRelTarget(ref.rId);
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Target part for externalLink relationship ${JSON.stringify(ref.rId)} (${targetPath ?? rel.target}) is missing`,
                    { path: targetPath ?? workbookRawPart.path },
                );
            }
            let parsed = byPath.get(extPart.path);
            if (parsed === undefined) {
                parsed = parseExternalLinkPart(extPart);
                byPath.set(extPart.path, parsed);
                this.onPartLoaded?.(parsed);
            }
            parts.push(parsed);
        }
        this.cachedExternalLinks = parts;
        return parts;
    }
}

function collectAnchorChartRIds(
    entries: readonly DrawingAnchorEntry[],
    key: 'chartRId' | 'chartExRId',
    out: string[],
): void {
    for (const entry of entries) {
        if (entry.type === 'alternateContent') {
            for (const choice of entry.choices) collectAnchorChartRIds(choice.anchors, key, out);
            if (entry.fallback) collectAnchorChartRIds(entry.fallback.anchors, key, out);
        } else {
            collectChartRIds(entry.object, key, out);
        }
    }
}

function collectChartRIds(obj: DrawingObject, key: 'chartRId' | 'chartExRId', out: string[]): void {
    if (obj.type === 'graphicFrame') {
        const id = obj.graphic[key];
        if (id !== undefined) out.push(id);
    } else if (obj.type === 'grpSp') {
        for (const child of obj.children) {
            collectChartRIds(child, key, out);
        }
    } else if (obj.type === 'alternateContent') {
        for (const choice of obj.choices) {
            for (const child of choice.objects) collectChartRIds(child, key, out);
        }
        for (const child of obj.fallback?.objects ?? []) collectChartRIds(child, key, out);
    }
}
