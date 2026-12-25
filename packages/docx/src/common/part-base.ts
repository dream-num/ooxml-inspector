import { type PartParseContext, finalizeDiagnostics } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { XmlDocument } from '@ooxml-inspector/xml';
import type { XmlPartModel } from './namespace.js';

/** 将流式解析所用字节的私有快照留给按需 XML Tree。 */
export function createXmlPartBase(
    part: Part,
    bytes: Uint8Array,
    ctx: PartParseContext,
): XmlPartModel {
    const snapshot = new Uint8Array(bytes);
    let cached: XmlDocument | undefined;
    return {
        path: part.path,
        rawPart: part,
        diagnostics: finalizeDiagnostics(ctx.diagnostics()),
        xmlDocument() {
            cached ??= XmlDocument.parseBytes(snapshot);
            return cached;
        },
    };
}
