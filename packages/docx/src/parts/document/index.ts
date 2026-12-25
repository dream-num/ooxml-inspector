import { PartParseContext } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { MATH_NS, MATH_STRICT_NS, WORD_NS, WORD_STRICT_NS } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import { parseHexColor, parseUcharHex } from '../../common/xml-attr.js';
import { DocxError } from '../../errors.js';
import { type DocumentBackground, type DocumentPart, THEME_COLORS } from './model.js';

// EG_BlockLevelElts 展开后属于 WordprocessingML 的直接子元素。
const BLOCK_ELEMENTS = new Set([
    'customXml',
    'sdt',
    'p',
    'tbl',
    'altChunk',
    'proofErr',
    'permStart',
    'permEnd',
    'bookmarkStart',
    'bookmarkEnd',
    'moveFromRangeStart',
    'moveFromRangeEnd',
    'moveToRangeStart',
    'moveToRangeEnd',
    'commentRangeStart',
    'commentRangeEnd',
    'customXmlInsRangeStart',
    'customXmlInsRangeEnd',
    'customXmlDelRangeStart',
    'customXmlDelRangeEnd',
    'customXmlMoveFromRangeStart',
    'customXmlMoveFromRangeEnd',
    'customXmlMoveToRangeStart',
    'customXmlMoveToRangeEnd',
    'ins',
    'del',
    'moveFrom',
    'moveTo',
]);

function invalid(ctx: PartParseContext, message: string): never {
    throw new DocxError('INVALID_DOCUMENT', `${message} in ${ctx.path}`, { path: ctx.path });
}

function readBackground(r: XmlReader, tag: XmlStartTag, ctx: PartParseContext): DocumentBackground {
    function attribute<T>(name: string, parse: (raw: string) => T | undefined): T | undefined {
        const raw = tag.attr(name, tag.namespace);
        if (raw === undefined) return undefined;
        const value = parse(raw);
        if (value === undefined) {
            invalid(ctx, `Invalid w:${name} ${JSON.stringify(raw)} on <w:background>`);
        }
        return value;
    }
    const background = {
        color: attribute('color', parseHexColor),
        themeColor: attribute('themeColor', (raw) => THEME_COLORS.find((color) => color === raw)),
        themeTint: attribute('themeTint', parseUcharHex),
        themeShade: attribute('themeShade', parseUcharHex),
    };
    let hasDrawing = false;
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'drawing' || hasDrawing) {
            invalid(ctx, `Unexpected or duplicate <w:${child.name}> in <w:background>`);
        }
        hasDrawing = true;
    });
    return background;
}

function readBody(r: XmlReader, ns: string, ctx: PartParseContext): void {
    const mathNs = ns === WORD_STRICT_NS ? MATH_STRICT_NS : MATH_NS;
    let hasSectPr = false;
    r.readChildren((child) => {
        if (child.namespace === mathNs && (child.name === 'oMath' || child.name === 'oMathPara')) {
            if (hasSectPr) invalid(ctx, `Unexpected <m:${child.name}> after final <w:sectPr>`);
            return;
        }
        if (child.namespace !== ns) return;
        if (hasSectPr) invalid(ctx, `Unexpected <w:${child.name}> after final <w:sectPr>`);
        if (child.name === 'sectPr') {
            hasSectPr = true;
        } else if (!BLOCK_ELEMENTS.has(child.name)) {
            invalid(ctx, `Unexpected <w:${child.name}> in <w:body>`);
        }
    });
}

/** 按 CT_Document 的声明顺序读取主文档，未建模子树由游标跳过。 */
export function parseDocumentPart(part: Part): DocumentPart {
    const bytes = part.bytes();
    const ctx = new PartParseContext(part.path);
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ns = root.namespace;
        if (root.name !== 'document' || (ns !== WORD_NS && ns !== WORD_STRICT_NS)) {
            invalid(
                ctx,
                `Expected WordprocessingML <document>, got <${root.name}> (${ns ?? 'no namespace'})`,
            );
        }
        const conformance = root.attr('conformance', ns);
        if (
            conformance !== undefined &&
            conformance !== 'strict' &&
            conformance !== 'transitional'
        ) {
            invalid(ctx, `Invalid w:conformance ${JSON.stringify(conformance)}`);
        }

        let background: DocumentBackground | undefined;
        let hasBody = false;
        r.readChildren((child) => {
            if (child.namespace !== ns) return;
            if (child.name === 'background' && background === undefined && !hasBody) {
                background = readBackground(r, child, ctx);
            } else if (child.name === 'body' && !hasBody) {
                hasBody = true;
                readBody(r, ns, ctx);
            } else {
                invalid(
                    ctx,
                    `Unexpected, duplicate or out-of-order <w:${child.name}> in <w:document>`,
                );
            }
        });
        return { ...createXmlPartBase(part, bytes, ctx), conformance, background, hasBody };
    });
}
