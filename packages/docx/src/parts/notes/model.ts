import type { XmlPartModel } from '../../common/namespace.js';
import type { BodyBlock } from '../shared/block.js';

/** w:footnotes。按声明顺序保留脚注，包括重复编号。 @public */
export interface FootnotesPart extends XmlPartModel {
    readonly footnotes: readonly Note[];
}

/** w:endnotes。按声明顺序保留尾注，包括重复编号。 @public */
export interface EndnotesPart extends XmlPartModel {
    readonly endnotes: readonly Note[];
}

/** ST_FtnEdn。注项类型由 w:type 声明，不从编号推断。 @public */
export type NoteType = 'normal' | 'separator' | 'continuationSeparator' | 'continuationNotice';

/** w:footnote 或 w:endnote 的内容声明。 @public */
export interface Note {
    /** 十进制标识，保留符号与前导零。 */
    readonly id: string;
    /** 省略时不补 normal。 */
    readonly type?: NoteType;
    /** 空注项保留空数组。 */
    readonly blocks: readonly BodyBlock[];
}
