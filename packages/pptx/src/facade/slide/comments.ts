import { type DrawingPoint2D, drawingTextBodyToPlainText } from '@ooxml-inspector/drawingml';
import { PptxError } from '../../errors.js';
import type { PresentationAuthor } from '../../parts/authors/index.js';
import type {
    LegacyComment,
    LegacyCommentAuthor,
    LegacyCommentsPart,
} from '../../parts/legacy-comments/index.js';
import type {
    ModernComment,
    ModernCommentReply,
    ModernCommentsPart,
} from '../../parts/modern-comments/types.js';

/** 传统批注，保留原文、位置和作者编号。 @public */
export interface FLegacyComment {
    readonly idx: number;
    readonly authorId: number;
    /** 经 commentAuthors.xml 关联的作者。缺少作者表或编号未命中时抛出 INVALID_COMMENTS。 */
    readonly author: LegacyCommentAuthor;
    /** 原始 dt，省略时为 undefined。 */
    readonly createdAt: string | undefined;
    /** 原始 pos，不换算坐标。 */
    readonly position: DrawingPoint2D;
    readonly text: string;
    readonly partModel: LegacyComment;
}

/** 现代批注回复及其作者与纯文本。 @public */
export interface FModernCommentReply {
    readonly id: string;
    readonly authorId: string;
    /** 经 authors.xml 按 GUID 忽略大小写查找，未命中或缺少作者表时为 undefined。 */
    readonly author: PresentationAuthor | undefined;
    /** 省略时按 MS-PPTX §2.16 补为 active。 */
    readonly status: 'active' | 'resolved' | 'closed';
    /** 原始 created，保留时区和精度。 */
    readonly createdAt: string;
    /** 经 drawingTextBodyToPlainText 转换的正文，省略 txBody 时为 undefined。 */
    readonly text: string | undefined;
    readonly partModel: ModernCommentReply;
}

/** 现代批注及其直属回复，任务属性和锚点经 partModel 读取。 @public */
export interface FModernComment extends FModernCommentReply {
    readonly title: string | undefined;
    readonly position: DrawingPoint2D | undefined;
    /** 按文档顺序保留回复，省略 replyLst 时为空数组。 */
    readonly replies: readonly FModernCommentReply[];
    readonly partModel: ModernComment;
}

export function buildLegacyComments(
    part: LegacyCommentsPart | undefined,
    findAuthor: (id: number) => LegacyCommentAuthor | undefined,
): readonly FLegacyComment[] {
    if (!part) return [];
    return part.comments.map((partModel) => {
        const { idx, authorId, dt, pos, text } = partModel;
        const author = findAuthor(authorId);
        if (!author) {
            throw new PptxError(
                'INVALID_COMMENTS',
                `Cannot resolve authorId ${authorId} for comment ${idx} in ${part.path}`,
                { path: part.path },
            );
        }
        return { idx, authorId, author, createdAt: dt, position: pos, text, partModel };
    });
}

export function buildModernComments(
    parts: readonly ModernCommentsPart[],
    findAuthor: (id: string) => PresentationAuthor | undefined,
): readonly FModernComment[] {
    function message<T extends ModernCommentReply>(partModel: T) {
        const { id, authorId, status, created, txBody } = partModel;
        return {
            id,
            authorId,
            author: findAuthor(authorId),
            status: status ?? 'active',
            createdAt: created,
            text: txBody && drawingTextBodyToPlainText(txBody),
            partModel,
        };
    }

    return parts.flatMap((part) =>
        part.comments.map((partModel) => ({
            ...message(partModel),
            title: partModel.title,
            position: partModel.pos,
            replies: partModel.replyLst?.map(message) ?? [],
        })),
    );
}
