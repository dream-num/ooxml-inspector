import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { W15_NS, W16CEX_NS, W16CID_NS, W16_NS } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import {
    parseDateTime,
    parseDecimalId,
    parseLongHex,
    parseOnOff,
    trimXmlWs,
} from '../../common/xml-attr.js';
import type { DocxErrorCode } from '../../errors.js';
import { readBlockContainer } from '../shared/block.js';
import {
    type WordHost,
    invalid,
    optional,
    readEmpty,
    readSequence,
    readWordRoot,
    required,
} from '../shared/reader.js';
import type {
    Comment,
    CommentExtended,
    CommentExtensible,
    CommentIdEntry,
    CommentsExtendedPart,
    CommentsExtensiblePart,
    CommentsIdsPart,
    CommentsPart,
    PeoplePart,
    Person,
    UnknownExtension,
} from './model.js';

/** xsd:token：裁剪首尾 XML 空白，并将内部连续空白折叠为单个空格。 */
function parseXmlToken(raw: string): string {
    return trimXmlWs(raw).replace(/[\t\n\r ]+/g, ' ');
}

/** w16cex:extLst 的子元素及其 uri 属性属于 w16 命名空间；宿主命名空间下的非法元素须拒绝。 */
function readExtLst(r: XmlReader, host: WordHost): readonly UnknownExtension[] {
    const extensions: UnknownExtension[] = [];
    r.readChildren((tag) => {
        if (tag.namespace === host.ns) {
            invalid(host, `Unexpected <w16cex:${tag.name}> in <w16cex:extLst>`);
        }
        if (tag.namespace !== W16_NS) return;
        if (tag.name !== 'ext') invalid(host, `Unexpected <w16:${tag.name}> in <w16cex:extLst>`);
        const uri = optional(host, tag, 'uri', parseXmlToken, W16_NS);
        const node = r.readNode();
        if (node.children().length !== 1) {
            invalid(host, '<w16:ext> must contain exactly one child element');
        }
        extensions.push({ type: 'unknown', uri, node });
    });
    return extensions;
}

/** 五种根均以有序的重复条目开头。仅 commentsExtensible 另允许末尾的 extLst。 */
function parseList<T>(
    part: Part,
    errorCode: DocxErrorCode,
    ns: string | undefined,
    root: string,
    item: string,
    read: (r: XmlReader, host: WordHost, tag: XmlStartTag) => T,
) {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const { host } = readWordRoot(r, part.path, root, errorCode, ns);
        const entries: T[] = [];
        let extLst: CommentsExtensiblePart['extLst'];
        readSequence(
            r,
            host,
            root,
            ns === W16CEX_NS ? [item, 'extLst'] : [item],
            (tag) => {
                if (tag.name === item) entries.push(read(r, host, tag));
                else extLst = readExtLst(r, host);
            },
            { complete: true, repeatable: [item] },
        );
        return { base: createXmlPartBase(part, bytes, host.ctx), entries, extLst };
    });
}

function readComment(r: XmlReader, host: WordHost, tag: XmlStartTag): Comment {
    const id = required(host, tag, 'id', parseDecimalId);
    const author = tag.attr('author', host.ns);
    const date = optional(host, tag, 'date', parseDateTime);
    const initials = tag.attr('initials', host.ns);
    return {
        id,
        ...(author !== undefined && { author }),
        ...(date !== undefined && { date }),
        ...(initials !== undefined && { initials }),
        ...readBlockContainer(r, host, 'comment'),
    };
}

export function parseCommentsPart(part: Part): CommentsPart {
    const { base, entries } = parseList(
        part,
        'INVALID_COMMENTS',
        undefined,
        'comments',
        'comment',
        readComment,
    );
    return { ...base, comments: entries };
}

function readCommentExtended(r: XmlReader, host: WordHost, tag: XmlStartTag): CommentExtended {
    const paraId = required(host, tag, 'paraId', parseLongHex);
    const paraIdParent = optional(host, tag, 'paraIdParent', parseLongHex);
    const done = optional(host, tag, 'done', parseOnOff);
    readEmpty(r, host, tag.name);
    return {
        paraId,
        ...(paraIdParent !== undefined && { paraIdParent }),
        ...(done !== undefined && { done }),
    };
}

export function parseCommentsExtendedPart(part: Part): CommentsExtendedPart {
    const { base, entries } = parseList(
        part,
        'INVALID_COMMENTS_EXTENDED',
        W15_NS,
        'commentsEx',
        'commentEx',
        readCommentExtended,
    );
    return { ...base, entries };
}

function readCommentId(r: XmlReader, host: WordHost, tag: XmlStartTag): CommentIdEntry {
    const paraId = required(host, tag, 'paraId', parseLongHex);
    const durableId = required(host, tag, 'durableId', parseLongHex);
    readEmpty(r, host, tag.name);
    return { paraId, durableId };
}

export function parseCommentsIdsPart(part: Part): CommentsIdsPart {
    const { base, entries } = parseList(
        part,
        'INVALID_COMMENTS_IDS',
        W16CID_NS,
        'commentsIds',
        'commentId',
        readCommentId,
    );
    return { ...base, entries };
}

function readCommentExtensible(r: XmlReader, host: WordHost, tag: XmlStartTag): CommentExtensible {
    const durableId = required(host, tag, 'durableId', parseLongHex);
    const dateUtc = optional(host, tag, 'dateUtc', parseDateTime);
    const intelligentPlaceholder = optional(host, tag, 'intelligentPlaceholder', parseOnOff);
    let extLst: CommentExtensible['extLst'];
    readSequence(
        r,
        host,
        tag.name,
        ['extLst'],
        () => {
            extLst = readExtLst(r, host);
        },
        { complete: true },
    );
    return {
        durableId,
        ...(dateUtc !== undefined && { dateUtc }),
        ...(intelligentPlaceholder !== undefined && { intelligentPlaceholder }),
        ...(extLst !== undefined && { extLst }),
    };
}

export function parseCommentsExtensiblePart(part: Part): CommentsExtensiblePart {
    const { base, entries, extLst } = parseList(
        part,
        'INVALID_COMMENTS_EXTENSIBLE',
        W16CEX_NS,
        'commentsExtensible',
        'commentExtensible',
        readCommentExtensible,
    );
    return { ...base, entries, ...(extLst !== undefined && { extLst }) };
}

function readPerson(r: XmlReader, host: WordHost, tag: XmlStartTag): Person {
    const author = required(host, tag, 'author', String);
    let presenceInfo: Person['presenceInfo'];
    readSequence(
        r,
        host,
        tag.name,
        ['presenceInfo'],
        (child) => {
            presenceInfo = {
                providerId: required(host, child, 'providerId', String),
                userId: required(host, child, 'userId', String),
            };
            readEmpty(r, host, child.name);
        },
        { complete: true },
    );
    return presenceInfo ? { author, presenceInfo } : { author };
}

export function parsePeoplePart(part: Part): PeoplePart {
    const { base, entries } = parseList(
        part,
        'INVALID_PEOPLE',
        W15_NS,
        'people',
        'person',
        readPerson,
    );
    return { ...base, people: entries };
}
