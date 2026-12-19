import type { Part } from '@ooxml-inspector/opc';
import { XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { XlsxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/** `[MS-XLSX]` `xl/threadedComments/threadedComment*.xml` 的工作表隐式关系类型 URI。 */
export const THREADED_COMMENT_REL_TYPE =
    'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';

const THREADED_COMMENTS_NS =
    'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const GUID_PATTERN = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;
const XML_UINT_PATTERN = /^\+?\d+$/;
const MAX_UINT = 0xffffffff;
const XSD_DATETIME_PATTERN =
    /^(-?\d{4,})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?(Z|[+-]\d{2}:\d{2})?$/;

/**
 * 线程批注内的 `@mention` 引用（`<mention>`，`[MS-XLSX]` `CT_Mention`）。
 * @public
 */
export interface ThreadedCommentMention {
    readonly mentionpersonId: string;
    readonly mentionId: string;
    readonly startIndex: number;
    readonly length: number;
}

/**
 * 单条线程批注或回复（`<threadedComment>`，`[MS-XLSX]` `CT_ThreadedComment`）。
 * @public
 */
export interface ThreadedComment {
    readonly ref: string | undefined;
    readonly dT: string | undefined;
    readonly personId: string | undefined;
    readonly id: string | undefined;
    readonly parentId: string | undefined;
    readonly done: boolean | undefined;
    readonly text: string | undefined;
    readonly mentions: readonly ThreadedCommentMention[];
}

/**
 * 线程批注 Part（`xl/threadedComments/threadedComment*.xml`，`[MS-XLSX]` `CT_ThreadedComments`）的 1:1 忠实只读模型。
 * @public
 */
export interface ThreadedCommentsPart extends XmlPartModel {
    readonly threadedComments: readonly ThreadedComment[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 流式解析 `xl/threadedComments/threadedComment*.xml` 为忠实的 {@link ThreadedCommentsPart}。
 */
export function parseThreadedCommentsPart(part: Part): ThreadedCommentsPart {
    const bytes = part.bytes();
    const partPath = part.path;
    const threadedComments: ThreadedComment[] = [];
    let extLst: readonly UnknownExtension[] = [];
    const seenIds = new Set<string>();

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (root.name !== 'ThreadedComments' || root.namespace !== THREADED_COMMENTS_NS) {
                throw new XlsxError(
                    'INVALID_THREADED_COMMENTS',
                    `Expected root element <ThreadedComments xmlns="${THREADED_COMMENTS_NS}"> in ${partPath}`,
                    { path: partPath },
                );
            }

            let sawExtLst = false;

            r.readChildren((child) => {
                if (child.namespace !== THREADED_COMMENTS_NS) {
                    return;
                }
                if (child.name === 'threadedComment') {
                    if (sawExtLst) {
                        throw new XlsxError(
                            'INVALID_THREADED_COMMENTS',
                            `<threadedComment> cannot appear after <extLst> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    const comment = readThreadedComment(r, child, partPath);
                    if (comment.id !== undefined) {
                        if (seenIds.has(comment.id)) {
                            throw new XlsxError(
                                'INVALID_THREADED_COMMENTS',
                                `Duplicate threadedComment id ${JSON.stringify(comment.id)} in ${partPath}`,
                                {
                                    path: partPath,
                                    ...(comment.ref !== undefined ? { cellRef: comment.ref } : {}),
                                },
                            );
                        }
                        seenIds.add(comment.id);
                    }
                    threadedComments.push(comment);
                    return;
                }
                if (child.name === 'extLst' && !sawExtLst) {
                    sawExtLst = true;
                    extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_THREADED_COMMENTS', partPath);
                    return;
                }
                throw new XlsxError(
                    'INVALID_THREADED_COMMENTS',
                    `Unexpected element <${child.name}> in <ThreadedComments> in ${partPath}`,
                    { path: partPath },
                );
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new XlsxError(
                'INVALID_THREADED_COMMENTS',
                `Invalid threadedComments XML: ${err.message}`,
                { path: partPath, cause: err },
            );
        }
        throw err;
    }

    return {
        path: partPath,
        rawPart: part,
        threadedComments,
        extLst,
        diagnostics: EMPTY_DIAGNOSTICS,
        xmlDocument: createLazyXmlDocument(bytes),
    };
}

function readThreadedComment(r: XmlReader, tag: XmlStartTag, partPath: string): ThreadedComment {
    const rawRef = tag.attr('ref');
    let ref: string | undefined;
    if (rawRef !== undefined) {
        const trimmed = trimXmlWs(rawRef);
        const parsedRange = parseCellRange(trimmed);
        if (parsedRange === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid ref ${JSON.stringify(rawRef)} on <threadedComment> in ${partPath}`,
                { path: partPath, cellRef: rawRef },
            );
        }
        ref = parsedRange.ref;
    }

    const rawDT = tag.attr('dT');
    let dT: string | undefined;
    if (rawDT !== undefined) {
        const trimmed = trimXmlWs(rawDT);
        if (!isValidXsdDateTime(trimmed)) {
            throw new XlsxError(
                'INVALID_THREADED_COMMENTS',
                `Invalid xsd:dateTime ${JSON.stringify(rawDT)} on <threadedComment dT> in ${partPath}`,
                { path: partPath, ...(ref !== undefined ? { cellRef: ref } : {}) },
            );
        }
        dT = trimmed;
    }

    const personId = parseOptionalGuid(
        tag.attr('personId'),
        '<threadedComment personId>',
        partPath,
        ref,
    );
    const id = parseOptionalGuid(tag.attr('id'), '<threadedComment id>', partPath, ref);
    const parentId = parseOptionalGuid(
        tag.attr('parentId'),
        '<threadedComment parentId>',
        partPath,
        ref,
    );
    const done = parseOptionalBool(tag.attr('done'), '<threadedComment done>', partPath, ref);

    let text: string | undefined;
    let mentions: readonly ThreadedCommentMention[] = [];
    // 0: initial, 1: after text, 2: after mentions, 3: after extLst
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== THREADED_COMMENTS_NS) {
            return;
        }
        switch (child.name) {
            case 'text':
                if (stage >= 1) {
                    throw new XlsxError(
                        'INVALID_THREADED_COMMENTS',
                        `Unexpected or duplicate <text> in <threadedComment> in ${partPath}`,
                        { path: partPath, ...(ref !== undefined ? { cellRef: ref } : {}) },
                    );
                }
                stage = 1;
                text = decodeXstring(r.readText());
                return;
            case 'mentions':
                if (stage >= 2) {
                    throw new XlsxError(
                        'INVALID_THREADED_COMMENTS',
                        `Unexpected or duplicate <mentions> in <threadedComment> in ${partPath}`,
                        { path: partPath, ...(ref !== undefined ? { cellRef: ref } : {}) },
                    );
                }
                stage = 2;
                mentions = readMentions(r, partPath, ref);
                return;
            case 'extLst':
                if (stage >= 3) {
                    throw new XlsxError(
                        'INVALID_THREADED_COMMENTS',
                        `Duplicate <extLst> in <threadedComment> in ${partPath}`,
                        { path: partPath, ...(ref !== undefined ? { cellRef: ref } : {}) },
                    );
                }
                stage = 3;
                return;
            default:
                throw new XlsxError(
                    'INVALID_THREADED_COMMENTS',
                    `Unexpected element <${child.name}> in <threadedComment> in ${partPath}`,
                    { path: partPath, ...(ref !== undefined ? { cellRef: ref } : {}) },
                );
        }
    });

    const textLen = text?.length ?? 0;
    for (const m of mentions) {
        if (m.startIndex + m.length > textLen) {
            throw new XlsxError(
                'INVALID_THREADED_COMMENTS',
                `Mention range [${m.startIndex}, ${m.startIndex + m.length}) exceeds comment text length (${textLen}) in ${partPath}`,
                { path: partPath, ...(ref !== undefined ? { cellRef: ref } : {}) },
            );
        }
    }

    return { ref, dT, personId, id, parentId, done, text, mentions };
}

function readMentions(
    r: XmlReader,
    partPath: string,
    cellRef: string | undefined,
): readonly ThreadedCommentMention[] {
    const out: ThreadedCommentMention[] = [];
    r.readChildren((child) => {
        if (child.namespace !== THREADED_COMMENTS_NS) {
            return;
        }
        if (child.name !== 'mention') {
            throw new XlsxError(
                'INVALID_THREADED_COMMENTS',
                `Unexpected element <${child.name}> in <mentions> in ${partPath}`,
                { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
            );
        }
        const mentionpersonId = parseRequiredGuid(
            child.attr('mentionpersonId'),
            '<mention mentionpersonId>',
            partPath,
            cellRef,
        );
        const mentionId = parseRequiredGuid(
            child.attr('mentionId'),
            '<mention mentionId>',
            partPath,
            cellRef,
        );
        const startIndex = parseRequiredUint(
            child.attr('startIndex'),
            '<mention startIndex>',
            partPath,
            cellRef,
        );
        const length = parseRequiredUint(
            child.attr('length'),
            '<mention length>',
            partPath,
            cellRef,
        );
        out.push({ mentionpersonId, mentionId, startIndex, length });
    });
    return out;
}

function trimXmlWs(raw: string): string {
    return raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

function parseRequiredGuid(
    raw: string | undefined,
    context: string,
    partPath: string,
    cellRef: string | undefined,
): string {
    if (raw === undefined) {
        throw new XlsxError(
            'INVALID_THREADED_COMMENTS',
            `Missing required attribute ${context} in ${partPath}`,
            { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
        );
    }
    const trimmed = trimXmlWs(raw);
    if (!GUID_PATTERN.test(trimmed)) {
        throw new XlsxError(
            'INVALID_THREADED_COMMENTS',
            `Invalid GUID ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
        );
    }
    return trimmed;
}

function parseOptionalGuid(
    raw: string | undefined,
    context: string,
    partPath: string,
    cellRef: string | undefined,
): string | undefined {
    return raw !== undefined ? parseRequiredGuid(raw, context, partPath, cellRef) : undefined;
}

function parseRequiredUint(
    raw: string | undefined,
    context: string,
    partPath: string,
    cellRef: string | undefined,
): number {
    if (raw === undefined) {
        throw new XlsxError(
            'INVALID_THREADED_COMMENTS',
            `Missing required attribute ${context} in ${partPath}`,
            { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
        );
    }
    const trimmed = trimXmlWs(raw);
    if (!XML_UINT_PATTERN.test(trimmed)) {
        throw new XlsxError(
            'INVALID_THREADED_COMMENTS',
            `Invalid unsigned integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < 0 || n > MAX_UINT) {
        throw new XlsxError(
            'INVALID_THREADED_COMMENTS',
            `Unsigned integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
        );
    }
    return n === 0 ? 0 : n;
}

function parseOptionalBool(
    raw: string | undefined,
    context: string,
    partPath: string,
    cellRef: string | undefined,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const trimmed = trimXmlWs(raw);
    if (trimmed === '1' || trimmed === 'true') {
        return true;
    }
    if (trimmed === '0' || trimmed === 'false') {
        return false;
    }
    throw new XlsxError(
        'INVALID_THREADED_COMMENTS',
        `Invalid boolean ${JSON.stringify(raw)} on ${context} in ${partPath}`,
        { path: partPath, ...(cellRef !== undefined ? { cellRef } : {}) },
    );
}

function isValidXsdDateTime(value: string): boolean {
    const m = XSD_DATETIME_PATTERN.exec(value);
    if (m === null) {
        return false;
    }
    const yearStr = m[1] ?? '';
    const yearDigits = yearStr.startsWith('-') ? yearStr.slice(1) : yearStr;
    if (yearDigits.length > 4 && yearDigits.startsWith('0')) {
        return false;
    }
    const year = Number(yearStr);
    const month = Number(m[2]);
    const day = Number(m[3]);
    const hour = Number(m[4]);
    const min = Number(m[5]);
    const sec = Number(m[6]);
    const frac = m[7];
    const tz = m[8];

    if (year === 0 || month < 1 || month > 12 || !isValidCalendarDay(year, month, day)) {
        return false;
    }
    if (hour === 24) {
        if (min !== 0 || sec !== 0 || (frac !== undefined && /[^0]/.test(frac))) {
            return false;
        }
    } else if (hour > 23 || min > 59 || sec > 59) {
        return false;
    }
    if (tz !== undefined && !isValidTimezone(tz)) {
        return false;
    }
    return true;
}

function isValidCalendarDay(year: number, month: number, day: number): boolean {
    if (day < 1) return false;
    const isLeap = (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
    const maxDays = [31, isLeap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    const limit = maxDays[month - 1];
    return limit !== undefined && day <= limit;
}

function isValidTimezone(tz: string): boolean {
    if (tz === 'Z') return true;
    const h = Number(tz.slice(1, 3));
    const m = Number(tz.slice(4, 6));
    if (m > 59) return false;
    if (h > 14 || (h === 14 && m !== 0)) return false;
    return true;
}
