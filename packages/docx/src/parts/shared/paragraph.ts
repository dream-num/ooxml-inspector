import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { W14_NS } from '../../common/namespace.js';
import { parseLongHex, parseOnOff } from '../../common/xml-attr.js';
import { type ParagraphProperties, readParagraphProperties } from './paragraph-props.js';
import { type Mutable, type WordHost, invalid, isMath, optional, required } from './reader.js';
import { type RunTrackChangeContent, readRunTrackChangeContent } from './run-track-change.js';

/**
 * 段落、超链接或简单域中的行内内容。保留关系标识和书签边界，不解引用。
 * @public
 */
export type ParagraphContent =
    | RunTrackChangeContent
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
      };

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

const MAX_DEPTH = 32;

export function readParagraph(r: XmlReader, host: WordHost, tag: XmlStartTag): Paragraph {
    const paraId = optional(host, tag, 'paraId', parseLongHex, W14_NS);
    const textId = optional(host, tag, 'textId', parseLongHex, W14_NS);
    const paragraph: Mutable<Paragraph> = readContainer(r, host, 'p');
    if (paraId !== undefined) paragraph.paraId = paraId;
    if (textId !== undefined) paragraph.textId = textId;
    return paragraph;
}

/** 行内容器共享 EG_PContent，仅段落和 Transitional 简单域有各自的可选前导元素。 */
export function readContainer(
    r: XmlReader,
    host: WordHost,
    parent: 'p' | 'hyperlink' | 'fldSimple' | 'sdtContent',
): Paragraph {
    const depth = host.inlineDepth ?? 0;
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
            case 'hyperlink':
                content.push({
                    type: 'hyperlink',
                    rId: tag.attr('id', host.relNs),
                    anchor: tag.attr('anchor', host.ns),
                    tooltip: tag.attr('tooltip', host.ns),
                    tgtFrame: tag.attr('tgtFrame', host.ns),
                    docLocation: tag.attr('docLocation', host.ns),
                    history: optional(host, tag, 'history', parseOnOff),
                    content: readContainer(r, { ...host, inlineDepth: depth + 1 }, 'hyperlink')
                        .content,
                });
                break;
            case 'fldSimple':
                content.push({
                    type: 'simpleField',
                    instr: required(host, tag, 'instr', String),
                    fldLock: optional(host, tag, 'fldLock', parseOnOff),
                    dirty: optional(host, tag, 'dirty', parseOnOff),
                    content: readContainer(r, { ...host, inlineDepth: depth + 1 }, 'fldSimple')
                        .content,
                });
                break;
            case 'subDoc':
                break;
            default: {
                const item = readRunTrackChangeContent(r, host, tag, parent);
                if (item) content.push(item);
            }
        }
    });
    return { pPr, content };
}
