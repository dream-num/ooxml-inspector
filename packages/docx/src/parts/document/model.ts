import type { XmlPartModel } from '../../common/namespace.js';
import type { ThemeColor } from '../shared/color.js';
import type { Paragraph } from '../shared/paragraph.js';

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
 * 正文直属的已建模块。
 * @public
 */
export type BodyBlock = { readonly type: 'paragraph'; readonly paragraph: Paragraph };

/**
 * w:body。blocks 按文档顺序排列，跳过表格、包装元素和节属性。
 * @public
 */
export interface DocumentBody {
    readonly blocks: readonly BodyBlock[];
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
