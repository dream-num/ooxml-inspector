import { DrawingMlError, parseChartPart } from '@ooxml-inspector/drawingml';
import type { ChartPart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';

import { isOfficeRelType } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { parseDrawingPart } from '../../parts/drawing/index.js';
import type { DrawingObject, DrawingPart } from '../../parts/drawing/index.js';
import { parseExternalLinkPart } from '../../parts/external-links/index.js';
import type { ExternalLinkPart } from '../../parts/external-links/index.js';
import type { ExternalReferenceRef } from '../../parts/workbook/index.js';

/**
 * 封装工作簿级跨 Part 关系解析与按路径去重缓存（绘图、图表与外部链接）。
 * @internal
 */
export class WorkbookRelLoader {
    private readonly drawingCacheByPath = new Map<string, DrawingPart>();
    private readonly chartCacheByPath = new Map<string, ChartPart>();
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
