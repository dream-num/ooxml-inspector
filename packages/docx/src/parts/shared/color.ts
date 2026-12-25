import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseHexColor, parseUcharHex } from '../../common/xml-attr.js';
import { type WordHost, oneOf, optional, required } from './reader.js';

const THEME_COLORS = [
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

const parseThemeColor = oneOf(THEME_COLORS);

export interface ThemeAttributes {
    readonly themeColor: ThemeColor | undefined;
    readonly themeTint: string | undefined;
    readonly themeShade: string | undefined;
}

export function readTheme(host: WordHost, tag: XmlStartTag): ThemeAttributes {
    return {
        themeColor: optional(host, tag, 'themeColor', parseThemeColor),
        themeTint: optional(host, tag, 'themeTint', parseUcharHex),
        themeShade: optional(host, tag, 'themeShade', parseUcharHex),
    };
}

const SHADING = [
    'nil',
    'clear',
    'solid',
    'horzStripe',
    'vertStripe',
    'reverseDiagStripe',
    'diagStripe',
    'horzCross',
    'diagCross',
    'thinHorzStripe',
    'thinVertStripe',
    'thinReverseDiagStripe',
    'thinDiagStripe',
    'thinHorzCross',
    'thinDiagCross',
    'pct5',
    'pct10',
    'pct12',
    'pct15',
    'pct20',
    'pct25',
    'pct30',
    'pct35',
    'pct37',
    'pct40',
    'pct45',
    'pct50',
    'pct55',
    'pct60',
    'pct62',
    'pct65',
    'pct70',
    'pct75',
    'pct80',
    'pct85',
    'pct87',
    'pct90',
    'pct95',
] as const;

/** CT_Shd 的前景图案与背景填充分别保留主题声明。 */
export interface Shading extends ThemeAttributes {
    readonly val: (typeof SHADING)[number];
    readonly color: string | undefined;
    readonly fill: string | undefined;
    readonly themeFill: ThemeColor | undefined;
    readonly themeFillTint: string | undefined;
    readonly themeFillShade: string | undefined;
}

export function readShading(host: WordHost, tag: XmlStartTag): Shading {
    return {
        val: required(host, tag, 'val', oneOf(SHADING)),
        color: optional(host, tag, 'color', parseHexColor),
        ...readTheme(host, tag),
        fill: optional(host, tag, 'fill', parseHexColor),
        themeFill: optional(host, tag, 'themeFill', parseThemeColor),
        themeFillTint: optional(host, tag, 'themeFillTint', parseUcharHex),
        themeFillShade: optional(host, tag, 'themeFillShade', parseUcharHex),
    };
}
