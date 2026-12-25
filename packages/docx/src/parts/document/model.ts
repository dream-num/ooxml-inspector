import type { XmlPartModel } from '../../common/namespace.js';

/**
 * 主文档显式声明的一致性类。
 * @public
 */
export type DocumentConformance = 'strict' | 'transitional';

export const THEME_COLORS = [
    'dark1',
    'light1',
    'dark2',
    'light2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hyperlink',
    'followedHyperlink',
    'none',
    'background1',
    'text1',
    'background2',
    'text2',
] as const;

/**
 * WordprocessingML 主题色（ST_ThemeColor）。
 * @public
 */
export type ThemeColor = (typeof THEME_COLORS)[number];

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
 * 主文档 Part（w:document）。块级内容和节属性可通过 xmlDocument() 检查。
 * @public
 */
export interface DocumentPart extends XmlPartModel {
    readonly conformance: DocumentConformance | undefined;
    readonly background: DocumentBackground | undefined;
    /** 是否显式声明 w:body，空元素也为 true。 */
    readonly hasBody: boolean;
}
