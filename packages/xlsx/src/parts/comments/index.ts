import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRef } from '../../common/cell-ref.js';
import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, xmlSpace } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readRevisionUid } from '../shared/revision-uid.js';
import { readRichText } from '../shared/rich-text.js';
import type { RichText } from '../shared/rich-text.js';

/**
 * 单条工作表单元格批注（对应 `<comment>`，ECMA-376 Part 1 §18.7.3）。
 * @public
 */
export interface SheetComment {
    /** 文件声明的单元格引用原文（对应 `ST_Ref` 属性 `ref`）。 */
    readonly ref: string;
    /** 指向 `<authors>` 列表的 0-based 作者索引。 */
    readonly authorId: number;
    readonly guid: string | undefined;
    readonly shapeId: number | undefined;
    /** 传统批注的修订标识 `xr:uid`，独立于 `guid` 和 `shapeId`。 */
    readonly uid: string | undefined;
    /** `<text>`（`CT_Rst`）忠实富文本批注正文。 */
    readonly text: RichText;
}

/**
 * `xl/comments*.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.7.6 `<comments>`）。
 * @public
 */
export interface CommentsPart extends XmlPartModel {
    readonly authors: readonly string[];
    readonly commentList: readonly SheetComment[];
    readonly extLst: readonly UnknownExtension[];
}

const GUID_PATTERN = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;
const COMMENTS_CHILD_ORDER = new Map<string, number>([
    ['authors', 0],
    ['commentList', 1],
    ['extLst', 2],
]);

/**
 * 通过 `XmlReader` 单遍流式解析批注 Part 为忠实的 `CommentsPart`。
 */
export function parseCommentsPart(part: Part): CommentsPart {
    const bytes = part.bytes();
    const partPath = part.path;

    let authors: readonly string[] | undefined;
    let commentList: readonly SheetComment[] | undefined;
    let extLst: readonly UnknownExtension[] = [];

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'comments')) {
            throw new XlsxError(
                'INVALID_COMMENTS',
                `Expected root element <comments> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        const commentsSpace = xmlSpace(root);
        let lastOrder = -1;
        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) {
                return;
            }
            const order = COMMENTS_CHILD_ORDER.get(child.name);
            if (order !== undefined) {
                if (order === lastOrder) {
                    throw new XlsxError(
                        'INVALID_COMMENTS',
                        `Duplicate <${child.name}> inside <comments> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (order < lastOrder) {
                    throw new XlsxError(
                        'INVALID_COMMENTS',
                        `Invalid element order for <${child.name}> inside <comments> in ${partPath}`,
                        { path: partPath },
                    );
                }
                lastOrder = order;
            }

            if (child.name === 'authors') {
                authors = readAuthors(r, partPath);
            } else if (child.name === 'commentList') {
                commentList = readCommentList(r, partPath, xmlSpace(child, commentsSpace));
            } else if (child.name === 'extLst') {
                extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_COMMENTS', partPath);
            }
        });
    });

    if (authors === undefined) {
        throw new XlsxError('INVALID_COMMENTS', `Missing required <authors> in ${partPath}`, {
            path: partPath,
        });
    }
    if (commentList === undefined) {
        throw new XlsxError('INVALID_COMMENTS', `Missing required <commentList> in ${partPath}`, {
            path: partPath,
        });
    }

    return {
        ...createXmlPartBase(part, bytes),
        authors,
        commentList,
        extLst,
    };
}

function readAuthors(r: XmlReader, partPath: string): readonly string[] {
    const authors: string[] = [];
    const seen = new Set<string>();
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'author')) {
            return;
        }
        const author = decodeXstring(r.readText());
        if (seen.has(author)) {
            throw new XlsxError(
                'INVALID_COMMENTS',
                `Duplicate <author> ${JSON.stringify(author)} in ${partPath}`,
                { path: partPath },
            );
        }
        seen.add(author);
        authors.push(author);
    });
    return authors;
}

function readCommentList(
    r: XmlReader,
    partPath: string,
    listSpace: boolean | undefined,
): readonly SheetComment[] {
    const comments: SheetComment[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'comment')) {
            return;
        }
        comments.push(readComment(r, child, partPath, xmlSpace(child, listSpace)));
    });
    return comments;
}

function readComment(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    commentSpace: boolean | undefined,
): SheetComment {
    const rawRef = tag.attr('ref');
    if (rawRef === undefined) {
        throw new XlsxError('INVALID_COMMENTS', `Missing ref on <comment> in ${partPath}`, {
            path: partPath,
        });
    }
    const cellRef = parseCellRef(rawRef);
    if (cellRef === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid ref ${JSON.stringify(rawRef)} on <comment> in ${partPath}`,
            { path: partPath, cellRef: rawRef },
        );
    }

    const rawAuthorId = tag.attr('authorId');
    const authorId = rawAuthorId !== undefined ? parseUnsignedInt(rawAuthorId) : undefined;
    if (authorId === undefined) {
        throw new XlsxError(
            'INVALID_COMMENTS',
            `Invalid authorId ${JSON.stringify(rawAuthorId)} on <comment> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawGuid = tag.attr('guid');
    let guid: string | undefined;
    if (rawGuid !== undefined) {
        const trimmed = rawGuid.trim();
        if (!GUID_PATTERN.test(trimmed)) {
            throw new XlsxError(
                'INVALID_COMMENTS',
                `Invalid guid ${JSON.stringify(rawGuid)} on <comment> in ${partPath}`,
                { path: partPath },
            );
        }
        guid = trimmed;
    }

    const rawShapeId = tag.attr('shapeId');
    let shapeId: number | undefined;
    if (rawShapeId !== undefined) {
        shapeId = parseUnsignedInt(rawShapeId);
        if (shapeId === undefined) {
            throw new XlsxError(
                'INVALID_COMMENTS',
                `Invalid shapeId ${JSON.stringify(rawShapeId)} on <comment> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    const uid = readRevisionUid(tag, partPath, 'INVALID_COMMENTS');
    let text: RichText | undefined;
    let sawCommentPr = false;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (child.name === 'text') {
            if (text !== undefined) {
                throw new XlsxError(
                    'INVALID_COMMENTS',
                    `Duplicate <text> inside <comment> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (sawCommentPr) {
                throw new XlsxError(
                    'INVALID_COMMENTS',
                    `Invalid element order: <text> must precede <commentPr> inside <comment> in ${partPath}`,
                    { path: partPath },
                );
            }
            text = readRichText(
                r,
                partPath,
                'INVALID_COMMENTS',
                cellRef.ref,
                xmlSpace(child, commentSpace),
            );
        } else if (child.name === 'commentPr') {
            if (sawCommentPr) {
                throw new XlsxError(
                    'INVALID_COMMENTS',
                    `Duplicate <commentPr> inside <comment> in ${partPath}`,
                    { path: partPath },
                );
            }
            sawCommentPr = true;
        }
    });

    if (text === undefined) {
        throw new XlsxError(
            'INVALID_COMMENTS',
            `Missing required <text> inside <comment> in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        ref: rawRef,
        authorId,
        guid,
        shapeId,
        uid,
        text,
    };
}
