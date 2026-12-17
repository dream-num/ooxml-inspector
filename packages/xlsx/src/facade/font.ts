import type { ThemePart } from '@ooxml-inspector/drawingml';
import type {
    Font,
    FontScheme,
    StylesPart,
    UnderlineValue,
    VerticalAlignFont,
} from '../parts/styles/index.js';
import type { FStyleColor } from './color.js';
import { createStyleColor } from './color.js';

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

export function createFontLookup(loadTheme: () => ThemePart | undefined) {
    const cache = new Map<Font, FFont>();
    return (styles: StylesPart, font: Font | undefined): FFont | undefined => {
        if (!font) return undefined;
        const cached = cache.get(font);
        if (cached) return cached;
        const result: FFont = {
            partModel: font,
            name: font.name,
            size: font.sz,
            bold: font.b,
            italic: font.i,
            underline: font.u,
            strike: font.strike,
            color: font.color && createStyleColor(font.color, styles, loadTheme),
            vertAlign: font.vertAlign,
            scheme: font.scheme,
        };
        cache.set(font, result);
        return result;
    };
}
