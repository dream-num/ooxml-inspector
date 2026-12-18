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

const VALID_PITCH_FAMILIES = new Set<number>([
    0, 1, 2, 16, 17, 18, 32, 33, 34, 48, 49, 50, 64, 65, 66, 80, 81, 82,
]);

export function readTextFontAttributes(
    tag: XmlStartTag,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextFont {
    const context = `<a:${tag.name}>`;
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
    let pitchFamily: number | undefined;
    if (rawPitchFamily !== undefined) {
        const pf = parseSignedInt(
            rawPitchFamily,
            `${context} pitchFamily`,
            errorCode,
            partPath,
            -128,
            127,
        );
        if (!VALID_PITCH_FAMILIES.has(pf)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid pitchFamily ${JSON.stringify(rawPitchFamily)} on ${context} in ${partPath}`,
                { path: partPath },
            );
        }
        pitchFamily = pf;
    }

    const rawCharset = tag.attr('charset');
    const charset =
        rawCharset !== undefined
            ? parseSignedInt(rawCharset, `${context} charset`, errorCode, partPath, -128, 127)
            : undefined;

    return { typeface, panose, pitchFamily, charset };
}
