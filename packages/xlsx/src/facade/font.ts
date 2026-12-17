import type {
    Font,
    FontScheme,
    StyleColor,
    UnderlineValue,
    VerticalAlignFont,
} from '../parts/styles/index.js';
import type { FStyleColor } from './color.js';

/**
 * 样式表中的字体。保留省略的属性和原始字体名称。
 * @public
 */
export interface FFont {
    readonly partModel: Font;
    readonly name: string | undefined;
    /** 字号，单位为磅。 */
    readonly size: number | undefined;
    readonly bold: boolean | undefined;
    readonly italic: boolean | undefined;
    readonly underline: UnderlineValue | undefined;
    readonly strike: boolean | undefined;
    readonly color: FStyleColor | undefined;
    readonly vertAlign: VerticalAlignFont | undefined;
    readonly scheme: FontScheme | undefined;
}

export function createFont(font: Font, color: (value: StyleColor) => FStyleColor): FFont {
    return {
        partModel: font,
        name: font.name,
        size: font.sz,
        bold: font.b,
        italic: font.i,
        underline: font.u,
        strike: font.strike,
        color: font.color && color(font.color),
        vertAlign: font.vertAlign,
        scheme: font.scheme,
    };
}
