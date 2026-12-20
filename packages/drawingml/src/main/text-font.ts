import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parsePanose, parseSignedInt } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';

/** DrawingML 字体声明（CT_TextFont）。省略的属性不补默认值。 @public */
export interface DrawingTextFont {
    readonly typeface: string;
    readonly panose: string | undefined;
    readonly pitchFamily: number | undefined;
    readonly charset: number | undefined;
}

/** 读取 CT_TextFont 属性，子元素由宿主校验。 @public */
export function readDrawingTextFontAttributes(
    tag: XmlStartTag,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextFont {
    const context = tag.name === 'font' ? '<font>' : `<a:${tag.name}>`;
    const typeface = tag.attr('typeface');
    if (typeface === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required typeface attribute on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const rawPanose = tag.attr('panose');
    const panose =
        rawPanose !== undefined
            ? parsePanose(rawPanose, `${context} panose`, errorCode, partPath)
            : undefined;

    const rawPitchFamily = tag.attr('pitchFamily');
    const pitchFamily =
        rawPitchFamily !== undefined
            ? parseSignedInt(
                  rawPitchFamily,
                  `${context} pitchFamily`,
                  errorCode,
                  partPath,
                  -128,
                  127,
              )
            : undefined;

    const rawCharset = tag.attr('charset');
    const charset =
        rawCharset !== undefined
            ? parseSignedInt(rawCharset, `${context} charset`, errorCode, partPath, -128, 127)
            : undefined;

    return { typeface, panose, pitchFamily, charset };
}
