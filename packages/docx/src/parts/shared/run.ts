import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { WP_NS, WP_STRICT_NS } from '../../common/namespace.js';
import { parseDecimalId, parseOnOff, parseShortHex } from '../../common/xml-attr.js';
import {
    type AlternateContent,
    type WordDrawing,
    readAlternateContent,
    readWordDrawing,
} from './drawing.js';
import {
    type WordHost,
    invalid,
    isAlternateContent,
    oneOf,
    optional,
    readEmpty,
    required,
} from './reader.js';
import { type RunProperties, readRunProperties } from './run-props.js';

/**
 * 文本片段内按文档顺序出现的声明。域字符保留为独立边界。
 * 删除区的文字保留为 delText，删除域指令保留为 delInstrText，不与普通文字合并。
 * @public
 */
export type RunContent =
    | { readonly type: 'drawing'; readonly drawing: WordDrawing }
    | { readonly type: 'alternateContent'; readonly alternateContent: RunAlternateContent }
    | { readonly type: 'text'; readonly text: string; readonly preserveSpace: boolean | undefined }
    | {
          readonly type: 'instrText';
          readonly text: string;
          readonly preserveSpace: boolean | undefined;
      }
    | {
          readonly type: 'delText';
          readonly text: string;
          readonly preserveSpace: boolean | undefined;
      }
    | {
          readonly type: 'delInstrText';
          readonly text: string;
          readonly preserveSpace: boolean | undefined;
      }
    | { readonly type: 'commentReference'; readonly id: string }
    | { readonly type: 'annotationRef' }
    | {
          readonly type: 'footnoteReference';
          readonly id: string;
          readonly customMarkFollows?: boolean;
      }
    | {
          readonly type: 'endnoteReference';
          readonly id: string;
          readonly customMarkFollows?: boolean;
      }
    | { readonly type: 'footnoteRef' }
    | { readonly type: 'endnoteRef' }
    | { readonly type: 'separator' }
    | { readonly type: 'continuationSeparator' }
    | { readonly type: 'tab' }
    | {
          readonly type: 'break';
          readonly breakType: 'textWrapping' | 'page' | 'column' | undefined;
          readonly clear: 'none' | 'left' | 'right' | 'all' | undefined;
      }
    | { readonly type: 'carriageReturn' }
    | { readonly type: 'noBreakHyphen' }
    | { readonly type: 'softHyphen' }
    | {
          readonly type: 'symbol';
          readonly font: string | undefined;
          readonly char: string | undefined;
      }
    | {
          readonly type: 'fieldChar';
          readonly fldCharType: 'begin' | 'separate' | 'end';
          readonly fldLock: boolean | undefined;
          readonly dirty: boolean | undefined;
      };

/**
 * w:r 内容位置的兼容分支，分支本身不含片段属性。
 * @public
 */
export type RunAlternateContent = AlternateContent<{ readonly content: readonly RunContent[] }>;

/**
 * w:r 的直接属性和内容。文本保留空白，不合并相邻节点。
 * @public
 */
export interface Run {
    readonly rPr: RunProperties | undefined;
    readonly content: readonly RunContent[];
}

// EG_RunInnerContent 中可由 XML Tree 检查的其他子树。
const SKIPPED = new Set([
    'contentPart',
    'dayShort',
    'monthShort',
    'yearShort',
    'dayLong',
    'monthLong',
    'yearLong',
    'pgNum',
    'object',
    'ruby',
    'ptab',
    'lastRenderedPageBreak',
]);

function readText(
    r: XmlReader,
    host: WordHost,
    tag: XmlStartTag,
    name: 't' | 'instrText' | 'delText' | 'delInstrText',
): RunContent {
    const space = tag.attr('space', 'http://www.w3.org/XML/1998/namespace');
    if (space !== undefined && space !== 'preserve' && space !== 'default')
        invalid(host, `Invalid xml:space on <w:${name}>`);
    const text = r.readSimpleText();
    if (text === undefined) invalid(host, `Unexpected child in <w:${name}>`);
    return {
        type: name === 't' ? 'text' : name,
        text,
        preserveSpace: space === undefined ? undefined : space === 'preserve',
    };
}

function readFieldChar(r: XmlReader, host: WordHost, tag: XmlStartTag): RunContent {
    const fldCharType = required(host, tag, 'fldCharType', oneOf(['begin', 'separate', 'end']));
    const fldLock = optional(host, tag, 'fldLock', parseOnOff);
    const dirty = optional(host, tag, 'dirty', parseOnOff);
    let hasData = false;
    r.readChildren((child) => {
        if (child.namespace !== host.ns) return;
        const transitional =
            !host.isStrict && (child.name === 'fldData' || child.name === 'numberingChange');
        if (hasData || (child.name !== 'ffData' && !transitional))
            invalid(host, `Unexpected <w:${child.name}> in <w:fldChar>`);
        hasData = true;
    });
    return { type: 'fieldChar', fldCharType, fldLock, dirty };
}

export function readRun(r: XmlReader, host: WordHost): Run {
    return readRunContainer(r, host, host.mceDepth ?? 0, true, false).run;
}

export function readDeletedRun(r: XmlReader, host: WordHost): Run {
    return readRunContainer(r, host, host.mceDepth ?? 0, true, true).run;
}

function readRunContainer(
    r: XmlReader,
    host: WordHost,
    depth: number,
    allowRPr: boolean,
    inDeletion: boolean,
): { readonly run: Run; readonly hasContent: boolean } {
    let rPr: RunProperties | undefined;
    const content: RunContent[] = [];
    let hasContent = false;
    r.readChildren((tag) => {
        if (isAlternateContent(tag)) {
            let branchHasContent = false;
            const alternateContent = readAlternateContent(r, host, tag, depth, (next) => {
                const sub = readRunContainer(
                    r,
                    host,
                    next,
                    allowRPr && !hasContent && rPr === undefined,
                    inDeletion,
                );
                if (sub.hasContent) branchHasContent = true;
                return { content: sub.run.content };
            });
            if (branchHasContent) hasContent = true;
            content.push({ type: 'alternateContent', alternateContent });
            return;
        }
        if (tag.namespace === (host.isStrict ? WP_STRICT_NS : WP_NS))
            invalid(host, `Unexpected <wp:${tag.name}> outside <w:drawing>`);
        if (tag.namespace !== host.ns) return;
        if (tag.name === 'rPr') {
            if (!allowRPr || hasContent || rPr !== undefined)
                invalid(host, 'Duplicate or out-of-order <w:rPr> in <w:r>');
            const parsed = readRunProperties(r, host);
            if (depth === 0) rPr = parsed;
            else rPr = parsed; // 标记本分支已出现 rPr，防止同分支重复；外层不提升，由 XML Tree 保留
            return;
        }
        hasContent = true;
        switch (tag.name) {
            case 'drawing':
                content.push({ type: 'drawing', drawing: readWordDrawing(r, host, depth) });
                break;
            case 't':
            case 'instrText':
            case 'delText':
            case 'delInstrText':
                if (inDeletion && tag.name === 't') invalid(host, 'Unexpected <w:t> in <w:del>');
                if (!inDeletion && tag.name === 'delText')
                    invalid(host, 'Unexpected <w:delText> outside <w:del>');
                content.push(readText(r, host, tag, tag.name));
                break;
            case 'commentReference':
                content.push({ type: tag.name, id: required(host, tag, 'id', parseDecimalId) });
                readEmpty(r, host, tag.name);
                break;
            case 'footnoteReference':
            case 'endnoteReference': {
                const id = required(host, tag, 'id', parseDecimalId);
                const customMarkFollows = optional(host, tag, 'customMarkFollows', parseOnOff);
                content.push({
                    type: tag.name,
                    id,
                    ...(customMarkFollows !== undefined && { customMarkFollows }),
                });
                readEmpty(r, host, tag.name);
                break;
            }
            case 'footnoteRef':
            case 'endnoteRef':
            case 'separator':
            case 'continuationSeparator':
                if (tag.attrs().some((attr) => attr.namespace === host.ns))
                    invalid(host, `Unexpected attribute on <w:${tag.name}>`);
                content.push({ type: tag.name });
                readEmpty(r, host, tag.name);
                break;
            case 'annotationRef':
                content.push({ type: tag.name });
                readEmpty(r, host, tag.name);
                break;
            case 'tab':
            case 'noBreakHyphen':
            case 'softHyphen':
                content.push({ type: tag.name });
                break;
            case 'cr':
                content.push({ type: 'carriageReturn' });
                break;
            case 'br':
                content.push({
                    type: 'break',
                    breakType: optional(
                        host,
                        tag,
                        'type',
                        oneOf(['textWrapping', 'page', 'column']),
                    ),
                    clear: optional(host, tag, 'clear', oneOf(['none', 'left', 'right', 'all'])),
                });
                break;
            case 'sym':
                content.push({
                    type: 'symbol',
                    font: tag.attr('font', host.ns),
                    char: optional(host, tag, 'char', parseShortHex),
                });
                break;
            case 'fldChar':
                content.push(readFieldChar(r, host, tag));
                break;
            default:
                if (!SKIPPED.has(tag.name) && !(tag.name === 'pict' && !host.isStrict))
                    invalid(host, `Unexpected <w:${tag.name}> in <w:r>`);
        }
    });
    return { run: { rPr, content }, hasContent };
}
