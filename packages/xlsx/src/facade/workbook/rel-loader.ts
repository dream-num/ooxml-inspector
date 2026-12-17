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
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';

import { isOfficeRelType } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { parseDrawingPart } from '../../parts/drawing/index.js';
import type { DrawingObject, DrawingPart } from '../../parts/drawing/index.js';
import { parseExternalLinkPart } from '../../parts/external-links/index.js';
import type { ExternalLinkPart } from '../../parts/external-links/index.js';
import { parsePivotCacheDefinitionPart } from '../../parts/pivot-cache-definition/index.js';
import type { PivotCacheDefinitionPart } from '../../parts/pivot-cache-definition/index.js';
import type { ExternalReferenceRef, PivotCacheRef } from '../../parts/workbook/index.js';
import { createLazySingleRelPart } from '../shared/lazy-rel-part.js';

/**
 * 封装工作簿级跨 Part 关系解析与按路径去重缓存（绘图、图表及其样式与配色、透视缓存定义与外部链接）。
 * @internal
 */
export class WorkbookRelLoader {
    private readonly drawingCacheByPath = new Map<string, DrawingPart>();
    private readonly chartExCacheByPath = new Map<string, ChartExPart>();
    private readonly chartCacheByPath = new Map<string, ChartPart>();
    private readonly pivotDefinitionsByPath = new Map<string, PivotCacheDefinitionPart>();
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

    readonly loadChartStyle = this.createChartStyleLoader('chartStyle', parseChartStylePart);
    readonly loadChartColorStyle = this.createChartStyleLoader(
        'chartColorStyle',
        parseChartColorStylePart,
    );

    private createChartStyleLoader<T>(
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
                        }
                        return style;
                    },
                });
                loaders.set(chart, load);
            }
            return load();
        };
    }

    private resolveChartParts<T>(
        drawing: DrawingPart,
        key: 'chartRId' | 'chartExRId',
        cache: Map<string, T>,
        parse: (part: Part) => T,
    ): readonly T[] {
        const chartRIds: string[] = [];
        for (const anchor of drawing.anchors) collectChartRIds(anchor.object, key, chartRIds);
        const charts: T[] = [];
        for (const rId of chartRIds) {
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
            let parsed = cache.get(target.path);
            if (parsed === undefined) {
                parsed = parse(target);
                cache.set(target.path, parsed);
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
