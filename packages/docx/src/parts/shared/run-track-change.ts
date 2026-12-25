import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseDecimalId, parseDecimalNumber } from '../../common/xml-attr.js';
import { type CommentRangeMarker, readCommentRangeMarker } from './comment-markup.js';
import { readContainer } from './paragraph.js';
import {
    RUN_LEVEL_ELEMENTS,
    type WordHost,
    invalid,
    oneOf,
    optional,
    readEmpty,
    required,
} from './reader.js';
import { type Run, readDeletedRun, readRun } from './run.js';
import { type SdtRun, readSdt } from './sdt.js';
import { type TrackChange, readAttribution } from './track-change.js';

/** 源和目标的范围边界，不配对起止或解析移动关系。 @public */
export type MoveRangeMarker =
    | (TrackChange & {
          readonly type: 'moveFromRangeStart' | 'moveToRangeStart';
          readonly name: string;
          readonly colFirst?: number | string;
          readonly colLast?: number | string;
          readonly displacedByCustomXml?: 'next' | 'prev';
      })
    | {
          readonly type: 'moveFromRangeEnd' | 'moveToRangeEnd';
          readonly id: string;
          readonly displacedByCustomXml?: 'next' | 'prev';
      };

/** 块级或行内的 CT_RunTrackChange，按原层级保留嵌套修订。 @public */
export interface RunTrackChange {
    readonly type: 'ins' | 'del' | 'moveFrom' | 'moveTo';
    /** Transitional 的插入缺少编号时为 undefined，并记录 MISSING_REQUIRED_ATTRIBUTE。 */
    readonly id?: string | undefined;
    readonly author?: string;
    readonly date?: string;
    readonly content: readonly RunTrackChangeContent[];
}

/** 修订容器内的直属内容，不含超链接或简单域。 @public */
export type RunTrackChangeContent =
    | RunTrackChange
    | SdtRun
    | MoveRangeMarker
    | CommentRangeMarker
    | { readonly type: 'run'; readonly run: Run }
    | { readonly type: 'bookmarkStart'; readonly id: number | string; readonly name: string }
    | { readonly type: 'bookmarkEnd'; readonly id: number | string };

const MAX_REVISION_DEPTH = 32;
const SKIPPED = new Set(['customXml', 'smartTag', 'dir', 'bdo']);

function readMoveRangeMarker(
    r: XmlReader,
    host: WordHost,
    tag: XmlStartTag,
    type: MoveRangeMarker['type'],
): MoveRangeMarker {
    const id = required(host, tag, 'id', parseDecimalId);
    const displacedByCustomXml = optional(
        host,
        tag,
        'displacedByCustomXml',
        oneOf(['next', 'prev']),
    );
    const range = { id, ...(displacedByCustomXml !== undefined && { displacedByCustomXml }) };
    if (type === 'moveFromRangeEnd' || type === 'moveToRangeEnd') {
        if (
            tag
                .attrs()
                .some(
                    (attr) =>
                        attr.namespace === host.ns &&
                        attr.name !== 'id' &&
                        attr.name !== 'displacedByCustomXml',
                )
        )
            invalid(host, `Unexpected attribute on <w:${type}>`);
        readEmpty(r, host, type);
        return { type, ...range };
    }
    const name = required(host, tag, 'name', String);
    const attribution = readAttribution(host, tag);
    const colFirst = optional(host, tag, 'colFirst', parseDecimalNumber);
    const colLast = optional(host, tag, 'colLast', parseDecimalNumber);
    readEmpty(r, host, type);
    return {
        type,
        ...range,
        name,
        ...attribution,
        ...(colFirst !== undefined && { colFirst }),
        ...(colLast !== undefined && { colLast }),
    };
}

/** 供块级和行内容器共用。调用方已校验宿主命名空间。 */
export function readRunLevelMarkup(
    r: XmlReader,
    host: WordHost,
    tag: XmlStartTag,
): CommentRangeMarker | MoveRangeMarker | RunTrackChange | undefined {
    switch (tag.name) {
        case 'commentRangeStart':
        case 'commentRangeEnd':
            return readCommentRangeMarker(r, host, tag, tag.name);
        case 'moveFromRangeStart':
        case 'moveFromRangeEnd':
        case 'moveToRangeStart':
        case 'moveToRangeEnd':
            return readMoveRangeMarker(r, host, tag, tag.name);
        case 'ins':
        case 'del':
        case 'moveFrom':
        case 'moveTo':
            return readRunTrackChange(
                r,
                {
                    ...host,
                    revisionDepth: (host.revisionDepth ?? 0) + 1,
                    inDeletion: host.inDeletion || tag.name === 'del',
                },
                tag,
                tag.name,
            );
    }
}

function readRunTrackChange(
    r: XmlReader,
    host: WordHost,
    tag: XmlStartTag,
    type: RunTrackChange['type'],
): RunTrackChange {
    if ((host.revisionDepth ?? 0) > MAX_REVISION_DEPTH)
        invalid(host, `Revision nesting exceeds ${MAX_REVISION_DEPTH} levels`);
    const id =
        !host.isStrict && type === 'ins'
            ? optional(host, tag, 'id', parseDecimalId)
            : required(host, tag, 'id', parseDecimalId);
    if (id === undefined)
        host.ctx.warn('MISSING_REQUIRED_ATTRIBUTE', 'Missing w:id on <w:ins>', {
            element: 'ins',
            attribute: 'id',
        });
    const attribution = readAttribution(host, tag);
    const content: RunTrackChangeContent[] = [];
    r.readChildren((child) => {
        if (child.namespace !== host.ns) return;
        const item = readRunTrackChangeContent(r, host, child, type);
        if (item) content.push(item);
    });
    return { type, id, ...attribution, content };
}

/** EG_ContentRunContent 也是段落、超链接和简单域的公共子集。 */
export function readRunTrackChangeContent(
    r: XmlReader,
    host: WordHost,
    tag: XmlStartTag,
    parent: string,
): RunTrackChangeContent | undefined {
    switch (tag.name) {
        case 'sdt':
            return readSdt(r, host, (nested) => readContainer(r, nested, 'sdtContent').content);
        case 'r':
            return {
                type: 'run',
                run: host.inDeletion ? readDeletedRun(r, host) : readRun(r, host),
            };
        case 'bookmarkStart':
            return {
                type: 'bookmarkStart',
                id: required(host, tag, 'id', parseDecimalNumber),
                name: required(host, tag, 'name', String),
            };
        case 'bookmarkEnd':
            return { type: 'bookmarkEnd', id: required(host, tag, 'id', parseDecimalNumber) };
        default:
            if (RUN_LEVEL_ELEMENTS.has(tag.name)) return readRunLevelMarkup(r, host, tag);
            if (!SKIPPED.has(tag.name))
                invalid(host, `Unexpected <w:${tag.name}> in <w:${parent}>`);
    }
}
