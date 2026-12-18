import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { DRAWINGML_MAIN_STRICT_NS } from '../common/namespace.js';
import { parseSignedInt, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readBlip } from './blip.js';
import type { DrawingBlip } from './blip.js';
import type { DrawingColor } from './color.js';
import { readDrawingFill } from './shape-props.js';
import type { DrawingTextFont } from './text-font.js';

const AUTONUMBER_SCHEMES = [
    'alphaLcParenBoth',
    'alphaUcParenBoth',
    'alphaLcParenR',
    'alphaUcParenR',
    'alphaLcPeriod',
    'alphaUcPeriod',
    'arabicParenBoth',
    'arabicParenR',
    'arabicPeriod',
    'arabicPlain',
    'romanLcParenBoth',
    'romanUcParenBoth',
    'romanLcParenR',
    'romanUcParenR',
    'romanLcPeriod',
    'romanUcPeriod',
    'circleNumDbPlain',
    'circleNumWdBlackPlain',
    'circleNumWdWhitePlain',
    'arabicDbPeriod',
    'arabicDbPlain',
    'ea1ChsPeriod',
    'ea1ChsPlain',
    'ea1ChtPeriod',
    'ea1ChtPlain',
    'ea1JpnChsDbPeriod',
    'ea1JpnKorPlain',
    'ea1JpnKorPeriod',
    'arabic1Minus',
    'arabic2Minus',
    'hebrew2Minus',
    'thaiAlphaPeriod',
    'thaiAlphaParenR',
    'thaiAlphaParenBoth',
    'thaiNumPeriod',
    'thaiNumParenR',
    'thaiNumParenBoth',
    'hindiAlphaPeriod',
    'hindiNumPeriod',
    'hindiNumParenR',
    'hindiAlpha1Period',
] as const;

/** 自动编号格式（ST_TextAutonumberScheme）。 @public */
export type DrawingTextAutonumberScheme = (typeof AUTONUMBER_SCHEMES)[number];

/** 项目符号颜色。 @public */
export type DrawingTextBulletColor =
    | { readonly type: 'buClrTx' }
    | { readonly type: 'buClr'; readonly color: DrawingColor };

/** 项目符号大小。buSzPct 以千分之一百分点计，buSzPts 以百分之一磅计。 @public */
export type DrawingTextBulletSize =
    | { readonly type: 'buSzTx' }
    | { readonly type: 'buSzPct'; readonly val: number }
    | { readonly type: 'buSzPts'; readonly val: number };

/** 项目符号字体。 @public */
export type DrawingTextBulletFont =
    | { readonly type: 'buFontTx' }
    | { readonly type: 'buFont'; readonly font: DrawingTextFont };

/** 段落的项目符号或自动编号声明（EG_TextBullet）。 @public */
export type DrawingTextBullet =
    | { readonly type: 'buNone' }
    | { readonly type: 'buChar'; readonly char: string }
    | { readonly type: 'buBlip'; readonly blip: DrawingBlip }
    | {
          readonly type: 'buAutoNum';
          /** a:buAutoNum 的 type 属性。 */
          readonly autoNumType: DrawingTextAutonumberScheme;
          readonly startAt: number | undefined;
      };

export function readBulletPercent(
    raw: string,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): number {
    // Excel 在 Transitional 文件中写出 ST_TextBulletSizeDecimal 整数。
    if (dmlNs !== DRAWINGML_MAIN_STRICT_NS && !raw.endsWith('%')) {
        return parseSignedInt(raw, '<a:buSzPct val>', errorCode, partPath, 25000, 400000);
    }
    // ST_TextBulletSizePercent 只接受 25% 至 400% 的整百分数，允许前导零。
    if (!/^0*(?:2[5-9]|[3-9][0-9]|[1-3][0-9]{2}|400)%$/.test(raw)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid val ${JSON.stringify(raw)} on <a:buSzPct> in ${partPath}`,
            { path: partPath },
        );
    }
    return Number(raw.slice(0, -1)) * 1000;
}

export function readAutoNumber(
    tag: XmlStartTag,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingTextBullet {
    const raw = tag.attr('type');
    const token = raw === undefined ? undefined : trimXmlWs(raw);
    const autoNumType = AUTONUMBER_SCHEMES.find((scheme) => scheme === token);
    if (autoNumType === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing or invalid type ${JSON.stringify(raw)} on <a:buAutoNum> in ${partPath}`,
            { path: partPath },
        );
    }
    const start = tag.attr('startAt');
    const startAt =
        start === undefined
            ? undefined
            : parseSignedInt(start, '<a:buAutoNum startAt>', errorCode, partPath, 1, 32767);
    return { type: 'buAutoNum', autoNumType, startAt };
}

export function readBulletBlip(
    r: XmlReader,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingBlip {
    let blip: DrawingBlip | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (child.name !== 'blip' || blip !== undefined) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected <a:${child.name}> in <a:buBlip> in ${partPath}`,
                { path: partPath },
            );
        }
        blip = readBlip(r, child, dmlNs, errorCode, partPath, readDrawingFill);
    });
    if (blip === undefined) {
        throw new DrawingMlError(errorCode, `Missing <a:blip> in <a:buBlip> in ${partPath}`, {
            path: partPath,
        });
    }
    return blip;
}
