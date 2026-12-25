import type { Part } from '@ooxml-inspector/opc';
import { XmlDocument } from '@ooxml-inspector/xml';
import { EMPTY_DIAGNOSTICS, type PartDiagnostic, finalizeDiagnostics } from './diagnostics.js';

/**
 * Transitional DrawingML Main（`a:`）命名空间。
 * @public
 */
export const DRAWINGML_MAIN_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
/**
 * Strict DrawingML Main（`a:`）命名空间。
 * @public
 */
export const DRAWINGML_MAIN_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/main';

/** Transitional DrawingML Diagram（dgm:）命名空间。@public */
export const DRAWINGML_DIAGRAM_NS = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
/** Strict DrawingML Diagram（dgm:）命名空间。@public */
export const DRAWINGML_DIAGRAM_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/diagram';

/**
 * Transitional DrawingML Chart（`c:`）命名空间。
 * @public
 */
export const DRAWINGML_CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
/**
 * Strict DrawingML Chart（`c:`）命名空间。
 * @public
 */
export const DRAWINGML_CHART_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/chart';

/** MS-ODRAWXML 图表样式和配色。 */
export const CHART_STYLE_NS = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';

/** Transitional OfficeDocument 关系命名空间。 */
export const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** Strict OfficeDocument 关系命名空间。 */
export const OFFICE_REL_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

/** 宿主可指定多个允许的命名空间，后续按命中子元素的实际命名空间解析。 */
export function matchesNamespace(
    actual: string | undefined,
    expected: string | readonly string[],
): actual is string {
    return (
        actual !== undefined &&
        (typeof expected === 'string' ? actual === expected : expected.includes(actual))
    );
}

/** 判断是否为 Transitional 或 Strict DrawingML Main 命名空间。 */
export function isDrawingMlMainNs(ns: string | undefined): ns is string {
    return ns === DRAWINGML_MAIN_NS || ns === DRAWINGML_MAIN_STRICT_NS;
}

/** 判断是否为 Transitional 或 Strict DrawingML Chart 命名空间。 */
export function isDrawingMlChartNs(ns: string | undefined): ns is string {
    return ns === DRAWINGML_CHART_NS || ns === DRAWINGML_CHART_STRICT_NS;
}

/**
 * DrawingML XML Part 忠实模型共享的基础契约。
 * @public
 */
export interface DrawingMlPartModel {
    readonly path: string;
    readonly rawPart: Part;
    /** 解析该 Part 时收集到的非致命规范违背诊断；无问题时为空数组。 */
    readonly diagnostics: readonly PartDiagnostic[];
    /** 首次调用时按需解析并缓存该 Part 完整的 `XmlDocument`；后续调用返回同一实例，解析失败不缓存。 */
    xmlDocument(): XmlDocument;
}

/** 构造 DrawingML Part 共享基础字段（路径、原始 Part、诊断数组与懒解析 XML Tree）。 */
export function createDrawingMlPartBase(
    part: Part,
    bytes: Uint8Array,
    diagnostics: readonly PartDiagnostic[] = EMPTY_DIAGNOSTICS,
): DrawingMlPartModel {
    return {
        path: part.path,
        rawPart: part,
        diagnostics: finalizeDiagnostics(diagnostics),
        xmlDocument: createLazyXmlDocument(bytes),
    };
}

/** 基于私有字节快照创建 Part 级按需 `xmlDocument()` 懒解析器。 */
export function createLazyXmlDocument(bytes: Uint8Array): () => XmlDocument {
    const snapshot = bytes.slice();
    let cached: XmlDocument | undefined;
    return () => {
        if (cached === undefined) {
            cached = XmlDocument.parseBytes(snapshot);
        }
        return cached;
    };
}
