const MIN_SIGNED_INT = -2147483648;
const MAX_SIGNED_INT = 2147483647;
const MAX_UNSIGNED_INT = 0xffffffff;
const MAX_POSITIVE_COORDINATE = 27273042316900;

const XML_SIGNED_INT_PATTERN = /^[+-]?\d+$/;
const XML_UNSIGNED_INT_PATTERN = /^\+?\d+$/;
const PCT_PATTERN = /^-?[0-9]+(?:\.[0-9]+)?%$/;

function isXmlWsChar(code: number): boolean {
    return code === 0x20 || code === 0x09 || code === 0x0d || code === 0x0a;
}

/** 仅裁剪 XML 1.0 空白字符（`#x20 | #x9 | #xD | #xA`），线性时间避免正则回溯。 */
export function trimXmlWs(raw: string): string {
    let start = 0;
    let end = raw.length;
    while (start < end && isXmlWsChar(raw.charCodeAt(start))) {
        start += 1;
    }
    while (end > start && isXmlWsChar(raw.charCodeAt(end - 1))) {
        end -= 1;
    }
    return start === 0 && end === raw.length ? raw : raw.slice(start, end);
}

/** 解析 `xsd:int`（`-2147483648`–`2147483647`）。 */
export function parseSignedInt(raw: string): number | undefined {
    const trimmed = trimXmlWs(raw);
    if (!XML_SIGNED_INT_PATTERN.test(trimmed)) {
        return undefined;
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < MIN_SIGNED_INT || n > MAX_SIGNED_INT) {
        return undefined;
    }
    return n === 0 ? 0 : n;
}

/** 解析 `xsd:unsignedInt`（`0`–`4294967295`）。 */
export function parseUnsignedInt(raw: string): number | undefined {
    const trimmed = trimXmlWs(raw);
    if (!XML_UNSIGNED_INT_PATTERN.test(trimmed)) {
        return undefined;
    }
    const n = Number(trimmed);
    return Number.isSafeInteger(n) && n >= 0 && n <= MAX_UNSIGNED_INT ? n : undefined;
}

/** 移除 XML 空白，校验 xsd:base64Binary 的字符、长度与末组填充位。 */
export function parseBase64Binary(raw: string): string | undefined {
    const value = raw.replace(/[ \t\r\n]+/g, '');
    if (value.length % 4 !== 0 || !/^[A-Za-z0-9+/]*={0,2}$/.test(value)) return undefined;
    if (value.endsWith('==')) {
        if (!/[AQgw]==$/.test(value)) return undefined;
    } else if (value.endsWith('=') && !/[AEIMQUYcgkosw048]=$/.test(value)) {
        return undefined;
    }
    return value;
}

/** 解析 `a:ST_PositiveCoordinate`（`0`–`27273042316900`）。 */
export function parsePositiveCoordinate(raw: string): number | undefined {
    const trimmed = trimXmlWs(raw);
    if (!XML_UNSIGNED_INT_PATTERN.test(trimmed)) {
        return undefined;
    }
    const n = Number(trimmed);
    return Number.isSafeInteger(n) && n >= 0 && n <= MAX_POSITIVE_COORDINATE ? n : undefined;
}

/** 解析 `xsd:boolean`（`'1' | 'true'` 为 `true`，`'0' | 'false'` 为 `false`）。 */
export function parseXmlBoolean(raw: string): boolean | undefined {
    const trimmed = trimXmlWs(raw);
    if (trimmed === '1' || trimmed === 'true') {
        return true;
    }
    if (trimmed === '0' || trimmed === 'false') {
        return false;
    }
    return undefined;
}

/** 将不含 `%` 的十进制字面量按十进制精确左移三位（`50` → `50000`）。 */
function scaleDecimalByThousand(numericLiteral: string): number {
    const negative = numericLiteral.startsWith('-');
    const unsigned = negative ? numericLiteral.slice(1) : numericLiteral;
    const dotIndex = unsigned.indexOf('.');
    const intPart = dotIndex === -1 ? unsigned : unsigned.slice(0, dotIndex);
    const fracPart = dotIndex === -1 ? '' : unsigned.slice(dotIndex + 1);
    const paddedFrac = fracPart.padEnd(3, '0');
    const shiftedInt = intPart + paddedFrac.slice(0, 3);
    const remainingFrac = paddedFrac.slice(3);
    const composed = `${negative ? '-' : ''}${shiftedInt}${remainingFrac.length > 0 ? `.${remainingFrac}` : ''}`;
    const value = Number(composed);
    return value === 0 ? 0 : value;
}

/**
 * 解析 `a:ST_Percentage`（统一折算为千分之一百分点，`100000 === 100%`）。
 * - Strict 仅接受带 `%` 的 `s:ST_Percentage` 字面量；
 * - Transitional 同时接受带 `%` 字面量与 `xsd:int` 整数。
 */
export function parsePercentage(raw: string, isStrict: boolean): number | undefined {
    const trimmed = trimXmlWs(raw);
    if (trimmed.endsWith('%')) {
        if (!PCT_PATTERN.test(trimmed)) {
            return undefined;
        }
        const scaled = scaleDecimalByThousand(trimmed.slice(0, -1));
        return Number.isFinite(scaled) ? scaled : undefined;
    }
    if (isStrict) {
        return undefined;
    }
    return parseSignedInt(trimmed);
}
