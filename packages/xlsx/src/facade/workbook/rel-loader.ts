import { DrawingMlError, parseChartPart } from '@ooxml-inspector/drawingml';
import type { ChartPart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';

import { isOfficeRelType } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { parseDrawingPart } from '../../parts/drawing/index.js';
import type { DrawingObject, DrawingPart } from '../../parts/drawing/index.js';
import { parseExternalLinkPart } from '../../parts/external-links/index.js';
import type { ExternalLinkPart } from '../../parts/external-links/index.js';
import { parsePivotCacheDefinitionPart } from '../../parts/pivot-cache-definition/index.js';
import type { PivotCacheDefinitionPart } from '../../parts/pivot-cache-definition/index.js';
import type { PivotCacheRecordsPart } from '../../parts/pivot-cache-records/index.js';
import { parsePivotCacheRecordsPart } from '../../parts/pivot-cache-records/index.js';
import type { ExternalReferenceRef, PivotCacheRef } from '../../parts/workbook/index.js';

/**
 * 封装工作簿级跨 Part 关系解析与按路径去重缓存（绘图、图表、透视缓存定义与外部链接）。
 * @internal
 */
export class WorkbookRelLoader {
    private readonly drawingCacheByPath = new Map<string, DrawingPart>();
    private readonly chartCacheByPath = new Map<string, ChartPart>();
    private readonly pivotDefinitionsByPath = new Map<string, PivotCacheDefinitionPart>();
    private readonly pivotRecordsByPath = new Map<string, PivotCacheRecordsPart>();
    private cachedPivotDefinitions: readonly PivotCacheDefinitionPart[] | undefined;
    private cachedExternalLinks: readonly ExternalLinkPart[] | undefined;

    /** 按关系 ID 解析并按路径缓存 `xl/drawings/drawing*.xml`。 */
    resolveDrawingForPart(ownerRawPart: Part, rId: string): DrawingPart {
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
            parsed = parseDrawingPart(target);
            this.drawingCacheByPath.set(target.path, parsed);
        }
        return parsed;
    }

    /** 按绘图锚点顺序解析并按路径缓存其引用的全部 `xl/charts/chart*.xml`。 */
    resolveChartsForDrawing(drawing: DrawingPart): readonly ChartPart[] {
        const chartRIds: string[] = [];
        for (const anchor of drawing.anchors) {
            if (anchor.object !== undefined) {
                collectChartRIds(anchor.object, chartRIds);
            }
        }
        const charts: ChartPart[] = [];
        for (const rId of chartRIds) {
            const rel = drawing.rawPart.relationship(rId);
            if (rel === undefined || !isOfficeRelType(rel.type, 'chart')) {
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
            let parsed = this.chartCacheByPath.get(target.path);
            if (parsed === undefined) {
                parsed = parseChartPart(target);
                this.chartCacheByPath.set(target.path, parsed);
            }
            charts.push(parsed);
        }
        return charts;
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
        let definition = this.pivotDefinitionsByPath.get(part.path);
        if (!definition) {
            definition = parsePivotCacheDefinitionPart(part);
            this.pivotDefinitionsByPath.set(part.path, definition);
        }
        return definition;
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
        let records = this.pivotRecordsByPath.get(part.path);
        if (!records) {
            records = parsePivotCacheRecordsPart(part);
            this.pivotRecordsByPath.set(part.path, records);
        }
        return records;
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
            }
            parts.push(parsed);
        }
        this.cachedExternalLinks = parts;
        return parts;
    }
}

function collectChartRIds(obj: DrawingObject, out: string[]): void {
    if (obj.type === 'graphicFrame' && obj.graphic.chartRId !== undefined) {
        out.push(obj.graphic.chartRId);
    } else if (obj.type === 'grpSp') {
        for (const child of obj.children) {
            collectChartRIds(child, out);
        }
    }
}
