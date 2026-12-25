import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { W14_NS } from '../../common/namespace.js';
import { parseDecimalNumber, parseLongHex, parseOnOff } from '../../common/xml-attr.js';
import { type CommentRangeMarker, readCommentRangeMarker } from './comment-markup.js';
import { type ParagraphProperties, readParagraphProperties } from './paragraph-props.js';
import {
    type Mutable,
    RUN_LEVEL_ELEMENTS,
    type WordHost,
    invalid,
    isMath,
    optional,
    required,
} from './reader.js';
import { type Run, readRun } from './run.js';

/**
 * 段落、超链接或简单域中的行内内容。保留关系标识和书签边界，不解引用。
 * @public
 */
export type ParagraphContent =
    | CommentRangeMarker
    | { readonly type: 'run'; readonly run: Run }
    | {
          readonly type: 'hyperlink';
          readonly rId: string | undefined;
          readonly anchor: string | undefined;
          readonly tooltip: string | undefined;
          readonly tgtFrame: string | undefined;
          readonly docLocation: string | undefined;
          readonly history: boolean | undefined;
          readonly content: readonly ParagraphContent[];
      }
    | {
          readonly type: 'simpleField';
          readonly instr: string;
          readonly fldLock: boolean | undefined;
          readonly dirty: boolean | undefined;
          readonly content: readonly ParagraphContent[];
      }
    | { readonly type: 'bookmarkStart'; readonly id: number | string; readonly name: string }
    | { readonly type: 'bookmarkEnd'; readonly id: number | string };

/**
 * w:p 的直接属性和按文档顺序排列的行内内容。
 * @public
 */
export interface Paragraph {
    /** w14:paraId，保留八位十六进制字面量。 */
    readonly paraId?: string;
    /** w14:textId，保留八位十六进制字面量。 */
    readonly textId?: string;
    readonly pPr: ParagraphProperties | undefined;
    readonly content: readonly ParagraphContent[];
}

const SKIPPED = new Set(['customXml', 'smartTag', 'sdt', 'dir', 'bdo', 'subDoc']);
const MAX_DEPTH = 32;

export function readParagraph(r: XmlReader, host: WordHost, tag: XmlStartTag): Paragraph {
    const paraId = optional(host, tag, 'paraId', parseLongHex, W14_NS);
    const textId = optional(host, tag, 'textId', parseLongHex, W14_NS);
    const paragraph: Mutable<Paragraph> = readContainer(r, host, 'p', 0);
    if (paraId !== undefined) paragraph.paraId = paraId;
    if (textId !== undefined) paragraph.textId = textId;
    return paragraph;
}

/** 三种容器共享 EG_PContent，仅段落和 Transitional 简单域有各自的可选前导元素。 */
function readContainer(
    r: XmlReader,
    host: WordHost,
    parent: 'p' | 'hyperlink' | 'fldSimple',
    depth: number,
): Paragraph {
    if (depth > MAX_DEPTH) invalid(host, `Inline nesting exceeds ${MAX_DEPTH} levels`);
    const content: ParagraphContent[] = [];
    let pPr: ParagraphProperties | undefined;
    let first = true;
    r.readChildren((tag) => {
        if (isMath(host, tag)) {
            first = false;
            return;
        }
        if (tag.namespace !== host.ns) return;
        const leading = first;
        first = false;
        switch (tag.name) {
            case 'pPr':
                if (parent !== 'p' || !leading)
                    invalid(host, `Unexpected or duplicate <w:pPr> in <w:${parent}>`);
                pPr = readParagraphProperties(r, host);
                break;
            case 'fldData':
                if (parent !== 'fldSimple' || host.isStrict || !leading)
                    invalid(host, `Unexpected <w:fldData> in <w:${parent}>`);
                break;
            case 'r':
                content.push({ type: 'run', run: readRun(r, host) });
                break;
            case 'hyperlink':
                content.push({
                    type: 'hyperlink',
                    rId: tag.attr('id', host.relNs),
                    anchor: tag.attr('anchor', host.ns),
                    tooltip: tag.attr('tooltip', host.ns),
                    tgtFrame: tag.attr('tgtFrame', host.ns),
                    docLocation: tag.attr('docLocation', host.ns),
                    history: optional(host, tag, 'history', parseOnOff),
                    content: readContainer(r, host, 'hyperlink', depth + 1).content,
                });
                break;
            case 'fldSimple':
                content.push({
                    type: 'simpleField',
                    instr: required(host, tag, 'instr', String),
                    fldLock: optional(host, tag, 'fldLock', parseOnOff),
                    dirty: optional(host, tag, 'dirty', parseOnOff),
                    content: readContainer(r, host, 'fldSimple', depth + 1).content,
                });
                break;
            case 'commentRangeStart':
            case 'commentRangeEnd':
                content.push(readCommentRangeMarker(r, host, tag, tag.name));
                break;
            case 'bookmarkStart':
                content.push({
                    type: 'bookmarkStart',
                    id: required(host, tag, 'id', parseDecimalNumber),
                    name: required(host, tag, 'name', String),
                });
                break;
            case 'bookmarkEnd':
                content.push({
                    type: 'bookmarkEnd',
                    id: required(host, tag, 'id', parseDecimalNumber),
                });
                break;
            default:
                if (!SKIPPED.has(tag.name) && !RUN_LEVEL_ELEMENTS.has(tag.name))
                    invalid(host, `Unexpected <w:${tag.name}> in <w:${parent}>`);
        }
    });
    return { pPr, content };
}
