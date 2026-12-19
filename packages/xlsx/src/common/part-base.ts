import {
    EMPTY_DIAGNOSTICS,
    type PartDiagnostic,
    finalizeDiagnostics,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { XmlDocument } from '@ooxml-inspector/xml';

export {
    EMPTY_DIAGNOSTICS,
    PartParseContext,
    finalizeDiagnostics,
} from '@ooxml-inspector/drawingml';
export type { PartDiagnostic, PartDiagnosticCode } from '@ooxml-inspector/drawingml';

/**
 * 所有 SpreadsheetML XML Part 忠实模型共享的基础契约。
 * @public
 */
export interface XmlPartModel {
    /** 对应 OPC Part 的规范化路径（如 `'/xl/worksheets/sheet1.xml'`）。 */
    readonly path: string;
    /** 底层 OPC `Part`。 */
    readonly rawPart: Part;
    /** 解析该 Part 时收集到的非致命规范违背诊断；无问题时为空数组。 */
    readonly diagnostics: readonly PartDiagnostic[];
    /** 首次调用时按需解析并缓存该 Part 完整的 `XmlDocument`；后续调用返回同一实例，解析失败不缓存。 */
    xmlDocument(): XmlDocument;
}

/**
 * 构造 SpreadsheetML XML Part 共享基础字段（路径、原始 Part、诊断数组与懒解析 XML Tree）。
 */
export function createXmlPartBase(
    part: Part,
    bytes: Uint8Array,
    diagnostics: readonly PartDiagnostic[] = EMPTY_DIAGNOSTICS,
): XmlPartModel {
    return {
        path: part.path,
        rawPart: part,
        diagnostics: finalizeDiagnostics(diagnostics),
        xmlDocument: createLazyXmlDocument(bytes),
    };
}

/**
 * 基于私有字节快照创建 Part 级按需 `xmlDocument()` 懒解析器。
 */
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
