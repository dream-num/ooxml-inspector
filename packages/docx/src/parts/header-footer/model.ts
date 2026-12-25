import type { XmlPartModel } from '../../common/namespace.js';
import type { BodyBlock } from '../shared/block.js';

/**
 * 页眉 Part（w:hdr）。按文档顺序保留直属段落和表格。
 * @public
 */
export interface HeaderPart extends XmlPartModel {
    readonly blocks: readonly BodyBlock[];
}

/**
 * 页脚 Part（w:ftr）。按文档顺序保留直属段落和表格。
 * @public
 */
export interface FooterPart extends XmlPartModel {
    readonly blocks: readonly BodyBlock[];
}
