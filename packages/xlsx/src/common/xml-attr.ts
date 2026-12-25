import type { XmlStartTag } from '@ooxml-inspector/xml';

/** XML 1.0 §2.10：仅 preserve 和 default 覆盖祖先的空白处理方式。 */
export function xmlSpace(tag: XmlStartTag, inherited?: boolean): boolean | undefined {
    const space = tag.attr('space', 'http://www.w3.org/XML/1998/namespace');
    if (space === 'preserve') return true;
    if (space === 'default') return false;
    return inherited;
}

const MAX_UNSIGNED_INT = 0xffffffff;

/** 仅裁剪 XML 1.0 空白字符（`#x20 | #x9 | #xD | #xA`）。 */
export function trimXmlWs(raw: string): string {
    return raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

/** 限定解析器只能移除 XML 空白，避免 String.trim() 一并剔除其他空白字符。 */
export function parseXmlToken<T>(
    raw: string,
    parse: (token: string) => T | undefined,
): T | undefined {
    const token = trimXmlWs(raw);
    return token.trim() === token ? parse(token) : undefined;
}

const MIN_SIGNED_INT = -2147483648;
const MAX_SIGNED_INT = 2147483647;
const XML_UNSIGNED_INT_PATTERN = /^\+?\d+$/;
const XML_SIGNED_INT_PATTERN = /^[+-]?\d+$/;
const XML_DOUBLE_PATTERN = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/** 解析 `xsd:unsignedInt`（`0`–`4294967295`，遵循 XSD 词法，允许前后空白、前导零与 `+`）。 */
export function parseUnsignedInt(raw: string): number | undefined {
    const trimmed = raw.trim();
    if (!XML_UNSIGNED_INT_PATTERN.test(trimmed)) {
        return undefined;
    }
    const n = Number(trimmed);
    return Number.isSafeInteger(n) && n >= 0 && n <= MAX_UNSIGNED_INT ? n : undefined;
}

/** 解析严格正的 `xsd:unsignedInt`（`1`–`4294967295`）。 */
export function parsePositiveUnsignedInt(raw: string): number | undefined {
    const n = parseUnsignedInt(raw);
    return n !== undefined && n >= 1 ? n : undefined;
}

/** 解析 `xsd:int`（`-2147483648`–`2147483647`，遵循 XSD 词法，允许前后空白、前导零与正负号）。 */
export function parseSignedInt(raw: string): number | undefined {
    const trimmed = raw.trim();
    if (!XML_SIGNED_INT_PATTERN.test(trimmed)) {
        return undefined;
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < MIN_SIGNED_INT || n > MAX_SIGNED_INT) {
        return undefined;
    }
    return n === 0 ? 0 : n;
}

/** 解析 `xsd:unsignedByte`（`0`–`255`，遵循 XSD 词法）。 */
export function parseUnsignedByte(raw: string): number | undefined {
    const n = parseUnsignedInt(raw);
    return n !== undefined && n <= 255 ? n : undefined;
}

/** 解析工作表大纲层级（`0`–`7`）。 */
export function parseOutlineLevel(raw: string): number | undefined {
    const n = parseUnsignedByte(raw);
    return n !== undefined && n <= 7 ? n : undefined;
}

/** 未限制为有限数的 xsd:double，允许特殊字面量与浮点溢出。 */
export function parseUnrestrictedXmlDouble(raw: string): number | undefined {
    const value = trimXmlWs(raw);
    if (value === 'INF') return Number.POSITIVE_INFINITY;
    if (value === '-INF') return Number.NEGATIVE_INFINITY;
    if (value === 'NaN') return Number.NaN;
    return XML_DOUBLE_PATTERN.test(value) ? Number(value) : undefined;
}

/** 按 `xsd:double` 词法解析有限十进制/科学计数法实数（拒绝 `0x`/`0b`/`0o` 等非十进制字面量）。 */
export function parseXmlDouble(raw: string): number | undefined {
    const trimmed = raw.trim();
    if (!XML_DOUBLE_PATTERN.test(trimmed)) {
        return undefined;
    }
    const n = Number(trimmed);
    return Number.isFinite(n) ? (n === 0 ? 0 : n) : undefined;
}

/** 解析 `xsd:boolean`（`'1' | 'true'` 为 `true`，`'0' | 'false'` 为 `false`，允许前后空白）。 */
export function parseXmlBoolean(raw: string): boolean | undefined {
    const trimmed = raw.trim();
    if (trimmed === '1' || trimmed === 'true') {
        return true;
    }
    if (trimmed === '0' || trimmed === 'false') {
        return false;
    }
    return undefined;
}

const XML_DATETIME_PATTERN =
    /^-?(\d{4,})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?(?:Z|([+-])(\d{2}):(\d{2}))?$/;

/** 校验 `xsd:dateTime` 词法格式及日历时间字段范围（允许前后空白）。 */
export function isValidXmlDateTime(raw: string): boolean {
    const m = XML_DATETIME_PATTERN.exec(raw.trim());
    if (m === null) {
        return false;
    }
    const year = Number(m[1]);
    const month = Number(m[2]);
    const day = Number(m[3]);
    const hour = Number(m[4]);
    const minute = Number(m[5]);
    const second = Number(m[6]);
    if (year === 0 || month < 1 || month > 12 || day < 1 || day > 31) {
        return false;
    }
    if (hour > 24 || minute > 59 || second > 59) {
        return false;
    }
    if (hour === 24 && (minute !== 0 || second !== 0)) {
        return false;
    }
    if (m[8] !== undefined && m[9] !== undefined) {
        const tzHour = Number(m[8]);
        const tzMin = Number(m[9]);
        if (tzHour > 14 || tzMin > 59 || (tzHour === 14 && tzMin !== 0)) {
            return false;
        }
    }
    return true;
}

const HEX_SHORT_PATTERN = /^[0-9A-Fa-f]{4}$/;
const BASE64_PATTERN =
    /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/][AQgw]==|[A-Za-z0-9+/]{2}[AEIMQUYcgkosw048]=)?$/;

/** 读取 ST_UnsignedShortHex 的两个字节，保留十六进制大小写。 */
export function parseUnsignedShortHex(raw: string): string | undefined {
    const value = trimXmlWs(raw);
    return HEX_SHORT_PATTERN.test(value) ? value : undefined;
}

/** 校验 xsd:base64Binary 的字符、长度与填充位，移除 XML 空白。 */
export function parseBase64Binary(raw: string): string | undefined {
    const compact = raw.replace(/[ \t\r\n]+/g, '');
    return BASE64_PATTERN.test(compact) ? compact : undefined;
}
