import type { DrawingPoint2D, DrawingTextBody } from '@ooxml-inspector/drawingml';
import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/** 现代批注的定位路径条目，不解引用目标。 @public */
export type CommentMoniker =
    | { readonly type: 'docMk' }
    | {
          readonly type: 'sldMk' | 'sldMasterMk' | 'sldLayoutMk';
          readonly cId: number | undefined;
          readonly sldId: number;
      }
    | {
          readonly type: 'spMk' | 'grpSpMk' | 'graphicFrameMk' | 'cxnSpMk' | 'picMk' | 'inkMk';
          readonly id: number;
          readonly creationId: string | undefined;
      }
    | {
          readonly type: 'txMk';
          readonly cp: number;
          readonly len: number | undefined;
          readonly context: { readonly len: number | undefined; readonly hash: number } | undefined;
      };

/** 现代批注锚点。绘图或文本可以声明多条定位路径。 @public */
export type ModernCommentAnchor =
    | { readonly type: 'unknownAnchor' }
    | {
          readonly type: 'sldMkLst' | 'deMkLst' | 'txMkLst';
          readonly monikers: readonly CommentMoniker[];
      };

/** 批注与回复共用的声明。时间保留 XML 日期时间字符串。 @public */
export interface ModernCommentReply {
    readonly id: string;
    readonly authorId: string;
    readonly status: 'active' | 'resolved' | 'closed' | undefined;
    readonly created: string;
    readonly txBody: DrawingTextBody | undefined;
    readonly extLst: readonly UnknownExtension[] | undefined;
}

/** 现代批注（MS-PPTX §2.16.3.3）。 @public */
export interface ModernComment extends ModernCommentReply {
    readonly anchors: readonly ModernCommentAnchor[];
    readonly pos: DrawingPoint2D | undefined;
    readonly replyLst: readonly ModernCommentReply[] | undefined;
    readonly startDate: string | undefined;
    readonly dueDate: string | undefined;
    readonly assignedTo: readonly string[] | undefined;
    /** 千分之一百分点，省略时不补零。 */
    readonly complete: number | undefined;
    readonly title: string | undefined;
}

/** 由幻灯片根级 commentRel 显式引用的现代批注列表。 @public */
export interface ModernCommentsPart extends XmlPartModel {
    readonly comments: readonly ModernComment[];
}
