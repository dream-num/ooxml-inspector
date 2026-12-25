import type { XmlNode } from '@ooxml-inspector/xml';
import type { XmlPartModel } from '../../common/namespace.js';
import type { BodyBlock } from '../shared/block.js';

/** w:comments。按声明顺序保留全部批注，包括重复编号。 @public */
export interface CommentsPart extends XmlPartModel {
    readonly comments: readonly Comment[];
}

/** w:comment。空批注的 blocks 为空数组。 @public */
export interface Comment {
    /** 十进制标识，保留符号与前导零。 */
    readonly id: string;
    /** 省略与显式空字符串分开保留。 */
    readonly author?: string;
    /** w:date 原始日期时间，不推定时区。 */
    readonly date?: string;
    readonly initials?: string;
    readonly blocks: readonly BodyBlock[];
}

/** w15:commentsEx。保留回复关系和完成状态的声明。 @public */
export interface CommentsExtendedPart extends XmlPartModel {
    readonly entries: readonly CommentExtended[];
}

/** w15:commentEx。段落标识指向批注末段，不解引用。 @public */
export interface CommentExtended {
    readonly paraId: string;
    readonly paraIdParent?: string;
    /** 省略时不补默认值，也不继承父项状态。 */
    readonly done?: boolean;
}

/** w16cid:commentsIds。批注末段与持久标识的对应声明。 @public */
export interface CommentsIdsPart extends XmlPartModel {
    readonly entries: readonly CommentIdEntry[];
}

/** w16cid:commentId。两个标识均保留八位十六进制字面量。 @public */
export interface CommentIdEntry {
    readonly paraId: string;
    readonly durableId: string;
}

/** w16:ext。保留可选的 w16:uri 和含完整载荷的独立节点。 @public */
export interface UnknownExtension {
    readonly type: 'unknown';
    readonly uri: string | undefined;
    readonly node: XmlNode;
}

/** w16cex:commentsExtensible。按声明顺序保留批注扩展属性。 @public */
export interface CommentsExtensiblePart extends XmlPartModel {
    readonly entries: readonly CommentExtensible[];
    /** 根末尾的 w16cex:extLst，显式空列表为 []。 */
    readonly extLst?: readonly UnknownExtension[];
}

/** w16cex:commentExtensible。按持久标识声明的扩展属性。 @public */
export interface CommentExtensible {
    readonly durableId: string;
    readonly dateUtc?: string;
    readonly intelligentPlaceholder?: boolean;
    /** 本条批注的 w16cex:extLst，显式空列表为 []。 */
    readonly extLst?: readonly UnknownExtension[];
}

/** w15:people。按声明顺序保留人员。 @public */
export interface PeoplePart extends XmlPartModel {
    readonly people: readonly Person[];
}

/** w15:person。不按作者名合并或关联批注。 @public */
export interface Person {
    readonly author: string;
    readonly presenceInfo?: {
        readonly providerId: string;
        readonly userId: string;
    };
}
