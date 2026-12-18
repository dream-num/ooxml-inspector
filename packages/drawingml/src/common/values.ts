import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';

const XML_SIGNED_INT_PATTERN = /^[+-]?\d+$/;
const XML_UNSIGNED_INT_PATTERN = /^\+?\d+$/;
const GUID_PATTERN = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;
const HEX_RGB6_PATTERN = /^[0-9A-Fa-f]{6}$/;
const HEX_PANOSE_PATTERN = /^[0-9A-Fa-f]{20}$/;

const PCT_PATTERN = /^-?[0-9]+(?:\.[0-9]+)?%$/;
const POS_PCT_PATTERN = /^[0-9]+(?:\.[0-9]+)?%$/;
const FIXED_PCT_PATTERN = /^-?(?:100|[0-9][0-9]?)(?:\.[0-9][0-9]?)?%$/;
const POS_FIXED_PCT_PATTERN = /^(?:100|[0-9][0-9]?)(?:\.[0-9][0-9]?)?%$/;

export const MIN_SIGNED_INT = -2147483648;
export const MAX_SIGNED_INT = 2147483647;
const MAX_UNSIGNED_INT = 0xffffffff;
const MAX_POSITIVE_FIXED_ANGLE = 21600000;

export type PercentageKind =
    | 'percentage'
    | 'positivePercentage'
    | 'fixedPercentage'
    | 'positiveFixedPercentage';

/** 仅裁剪 XML 1.0 空白字符（`#x20 | #x9 | #xD | #xA`）。 */
export function trimXmlWs(raw: string): string {
    return raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

/** 读取带花括号的 `ST_Guid`（ECMA-376 Part 1 §22.9.2.4）。 */
export function parseGuid(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): string {
    const id = trimXmlWs(raw);
    if (!GUID_PATTERN.test(id)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid GUID id ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return id;
}

/** 严格解析 `xsd:int`（可指定上下界）。 */
export function parseSignedInt(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    min = MIN_SIGNED_INT,
    max = MAX_SIGNED_INT,
): number {
    const trimmed = trimXmlWs(raw);
    if (!XML_SIGNED_INT_PATTERN.test(trimmed)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < min || n > max) {
        throw new DrawingMlError(
            errorCode,
            `Integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

/** 严格解析 `xsd:unsignedInt`。 */
export function parseUnsignedInt(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    max = MAX_UNSIGNED_INT,
): number {
    const trimmed = trimXmlWs(raw);
    if (!XML_UNSIGNED_INT_PATTERN.test(trimmed)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid unsigned integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < 0 || n > max) {
        throw new DrawingMlError(
            errorCode,
            `Unsigned integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

/** 严格解析 `xsd:boolean`。 */
export function parseXmlBoolean(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): boolean {
    const trimmed = trimXmlWs(raw);
    if (trimmed === '1' || trimmed === 'true') {
        return true;
    }
    if (trimmed === '0' || trimmed === 'false') {
        return false;
    }
    throw new DrawingMlError(
        errorCode,
        `Invalid boolean ${JSON.stringify(raw)} on ${context} in ${partPath}`,
        { path: partPath },
    );
}

/** 校验 `s:ST_HexColorRGB`（6 位十六进制 `RRGGBB`）。 */
export function parseHexColorRgb(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): string {
    const trimmed = trimXmlWs(raw);
    if (!HEX_RGB6_PATTERN.test(trimmed)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid hex RGB color ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return trimmed;
}

/** 校验 `s:ST_Panose`（20 位十六进制）。 */
export function parsePanose(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): string {
    const trimmed = trimXmlWs(raw);
    if (!HEX_PANOSE_PATTERN.test(trimmed)) {
        throw new DrawingMlError(
            errorCode,
            `Invalid PANOSE value ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return trimmed;
}

/** 解析 `ST_Angle`（60,000 分之一度，`xsd:int`）。 */
export function parseAngle(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): number {
    return parseSignedInt(raw, context, errorCode, partPath);
}

/** 解析 `ST_PositiveFixedAngle`（`0 <= val < 21600000`）。 */
export function parsePositiveFixedAngle(
    raw: string,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): number {
    return parseSignedInt(raw, context, errorCode, partPath, 0, MAX_POSITIVE_FIXED_ANGLE - 1);
}

/**
 * 解析 DrawingML 百分比（统一折算为千分之一百分点，即 `100000 === 100%`）。
 * - Strict 仅接受带 `%` 的 `s:ST_*Percentage` 字面量（不支持原始整数字面量）；
 * - Transitional 同时接受带 `%` 字面量与 1/1000 百分点整数（如 `50000`）。
 */
export function parsePercentage(
    raw: string,
    isStrict: boolean,
    kind: PercentageKind,
    context: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): number {
    if (raw.endsWith('%')) {
        const valid =
            (kind === 'percentage' && PCT_PATTERN.test(raw)) ||
            (kind === 'positivePercentage' && POS_PCT_PATTERN.test(raw)) ||
            (kind === 'fixedPercentage' && FIXED_PCT_PATTERN.test(raw)) ||
            (kind === 'positiveFixedPercentage' && POS_FIXED_PCT_PATTERN.test(raw));
        if (!valid) {
            throw new DrawingMlError(
                errorCode,
                `Invalid ${kind} ${JSON.stringify(raw)} on ${context} in ${partPath}`,
                { path: partPath },
            );
        }
        const pct = Number(raw.slice(0, -1));
        if (!Number.isFinite(pct)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid ${kind} ${JSON.stringify(raw)} on ${context} in ${partPath}`,
                { path: partPath },
            );
        }
        if (
            (kind === 'fixedPercentage' && Math.abs(pct) > 100) ||
            (kind === 'positiveFixedPercentage' && (pct < 0 || pct > 100))
        ) {
            throw new DrawingMlError(
                errorCode,
                `${kind} out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
                { path: partPath },
            );
        }
        const scaled = scaleDecimalByThousand(raw.slice(0, -1));
        if (!Number.isFinite(scaled)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid ${kind} ${JSON.stringify(raw)} on ${context} in ${partPath}`,
                { path: partPath },
            );
        }
        return scaled === 0 ? 0 : scaled;
    }

    if (isStrict) {
        throw new DrawingMlError(
            errorCode,
            `Strict ${kind} requires '%' suffix, got ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }

    const min =
        kind === 'positivePercentage' || kind === 'positiveFixedPercentage'
            ? 0
            : kind === 'fixedPercentage'
              ? -100000
              : MIN_SIGNED_INT;
    const max =
        kind === 'fixedPercentage' || kind === 'positiveFixedPercentage' ? 100000 : MAX_SIGNED_INT;

    return parseSignedInt(raw, context, errorCode, partPath, min, max);
}

function scaleDecimalByThousand(numStr: string): number {
    const neg = numStr.startsWith('-');
    const unsigned = neg ? numStr.slice(1) : numStr;
    const dotIdx = unsigned.indexOf('.');
    const intPart = dotIdx === -1 ? unsigned : unsigned.slice(0, dotIdx);
    const fracPart = dotIdx === -1 ? '' : unsigned.slice(dotIdx + 1);
    let shifted: string;
    if (fracPart.length <= 3) {
        shifted = `${intPart}${fracPart.padEnd(3, '0')}`;
    } else {
        shifted = `${intPart}${fracPart.slice(0, 3)}.${fracPart.slice(3)}`;
    }
    const n = Number(neg ? `-${shifted}` : shifted);
    return n === 0 ? 0 : n;
}
