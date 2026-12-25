import type { XmlPartModel } from '../../common/namespace.js';
import type { BodyBlock } from '../shared/block.js';
import type { ThemeColor } from '../shared/color.js';
import type { SectionProperties } from '../shared/section-props.js';

/**
 * 主文档显式声明的一致性类。
 * @public
 */
export type DocumentConformance = 'strict' | 'transitional';

/**
 * 整页背景的颜色声明，未解析主题或应用颜色变换。
 * @public
 */
export interface DocumentBackground {
    /** auto 或六位十六进制 RGB。 */
    readonly color: string | undefined;
    readonly themeColor: ThemeColor | undefined;
    /** 两位十六进制字面量。 */
    readonly themeTint: string | undefined;
    /** 两位十六进制字面量。 */
    readonly themeShade: string | undefined;
}

/**
 * w:body。blocks 按文档顺序收录直属段落、表格和批注范围标记。
 * @public
 */
export interface DocumentBody {
    readonly blocks: readonly BodyBlock[];
    /** 仅含正文末尾的节属性，其他节保留在段落属性中。 */
    readonly sectPr: SectionProperties | undefined;
}

/**
 * 主文档 Part（w:document）。未建模内容可通过 xmlDocument() 检查。
 * @public
 */
export interface DocumentPart extends XmlPartModel {
    readonly conformance: DocumentConformance | undefined;
    readonly background: DocumentBackground | undefined;
    /** 缺失为 undefined，显式空正文含空 blocks。 */
    readonly body: DocumentBody | undefined;
}
