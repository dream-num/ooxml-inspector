const MAX_UNSIGNED_LONG = '18446744073709551615';
const MEASURE = /^-?[0-9]+(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)$/;

/** 只裁剪 XML 1.0 的四个空白字符。 */
export function trimXmlWs(raw: string): string {
    let start = 0;
    let end = raw.length;
    const ws = ' \t\r\n';
    while (start < end && ws.includes(raw.charAt(start))) start++;
    while (end > start && ws.includes(raw.charAt(end - 1))) end--;
    return raw.slice(start, end);
}

/** 仅在 CT_OnOff 元素存在时读取 w:val。省略属性为真，非法词法返回 undefined。 */
export function parseOnOff(raw: string | undefined, isStrict: boolean): boolean | undefined {
    if (raw === undefined) return true;
    if (!isStrict) {
        if (raw === 'on') return true;
        if (raw === 'off') return false;
    }
    const value = trimXmlWs(raw);
    if (value === 'true' || value === '1') return true;
    if (value === 'false' || value === '0') return false;
    return undefined;
}

/** ST_DecimalNumber 的原始十进制标识，保留符号和前导零。 */
export function parseDecimalId(raw: string): string | undefined {
    const value = trimXmlWs(raw);
    return /^[+-]?[0-9]+$/.test(value) ? value : undefined;
}

/** xsd:integer 无固定位宽，超出安全整数范围时保留十进制字面量。 */
export function parseDecimalNumber(raw: string): number | string | undefined {
    const value = parseDecimalId(raw);
    if (value === undefined) return undefined;
    const n = Number(value);
    return Number.isSafeInteger(n) ? (n === 0 ? 0 : n) : value;
}

/** xsd:unsignedLong 的值域在去符号和前导零后按位数及字典序校验。 */
export function parseUnsignedDecimalNumber(raw: string): number | string | undefined {
    const value = parseDecimalNumber(raw);
    if (value === undefined) return undefined;
    if (typeof value === 'number') return value >= 0 ? value : undefined;
    if (value.startsWith('-')) return undefined;
    const digits = value.replace(/^\+?0*/, '');
    if (
        digits.length > MAX_UNSIGNED_LONG.length ||
        (digits.length === MAX_UNSIGNED_LONG.length && digits > MAX_UNSIGNED_LONG)
    ) {
        return undefined;
    }
    return value;
}

/** 无单位为 1/20 磅，带单位的分支原样保留（xsd:string 模式不裁剪空白）。 */
export function parseTwipsMeasure(raw: string): number | string | undefined {
    return !raw.startsWith('-') && MEASURE.test(raw) ? raw : parseUnsignedDecimalNumber(raw);
}

/** 有符号的 1/20 磅整数或 ST_UniversalMeasure（xsd:string 模式不裁剪空白）。 */
export function parseSignedTwipsMeasure(raw: string): number | string | undefined {
    return MEASURE.test(raw) ? raw : parseDecimalNumber(raw);
}

/** 无单位为半磅，联合类型的词法与 ST_TwipsMeasure 相同。 */
export function parseHpsMeasure(raw: string): number | string | undefined {
    return parseTwipsMeasure(raw);
}

/** 仅接受以 1/8 磅计的无符号整数。 */
export function parseEighthPointMeasure(raw: string): number | string | undefined {
    return parseUnsignedDecimalNumber(raw);
}

/** ST_HexColor 保留 RGB 的原始大小写（auto 为 xsd:string 枚举，不裁剪空白）。 */
export function parseHexColor(raw: string): string | undefined {
    if (raw === 'auto') return 'auto';
    const value = trimXmlWs(raw);
    return /^[0-9a-fA-F]{6}$/.test(value) ? value : undefined;
}

/** ST_UcharHexNumber 为一个字节，保留前导零与大小写。 */
export function parseUcharHex(raw: string): string | undefined {
    const value = trimXmlWs(raw);
    return /^[0-9a-fA-F]{2}$/.test(value) ? value : undefined;
}

/** ST_ShortHexNumber 为两字节，保留前导零与大小写。 */
export function parseShortHex(raw: string): string | undefined {
    const value = trimXmlWs(raw);
    return /^[0-9a-fA-F]{4}$/.test(value) ? value : undefined;
}

/** ST_DecimalNumberOrPercent 仅在 Transitional 下接受无百分号的整数。 */
export function parseDecimalNumberOrPercent(
    raw: string,
    isStrict: boolean,
): number | string | undefined {
    if (/^-?[0-9]+(?:\.[0-9]+)?%$/.test(raw)) return raw;
    return isStrict ? undefined : parseDecimalNumber(raw);
}

/** CT_TblWidth 的百分比与带单位长度保留字面量，Transitional 另接受裸整数。 */
export function parseMeasurementOrPercent(
    raw: string,
    isStrict: boolean,
): number | string | undefined {
    return MEASURE.test(raw) ? raw : parseDecimalNumberOrPercent(raw, isStrict);
}

/** ST_LongHexNumber 为四字节，保留前导零与大小写。 */
export function parseLongHex(raw: string): string | undefined {
    const value = trimXmlWs(raw);
    return /^[0-9a-fA-F]{8}$/.test(value) ? value : undefined;
}

/** ST_DateTime 沿用 xsd:dateTime，时区可省略，不换算时间。 */
export function parseDateTime(raw: string): string | undefined {
    const value = trimXmlWs(raw);
    const match =
        /^-?(\d{4}|[1-9]\d{4,})-(\d{2})-(\d{2})T(?:(?:[01]\d|2[0-3]):[0-5]\d:[0-5]\d(?:\.\d+)?|24:00:00(?:\.0+)?)(?:Z|[+-](?:(?:0\d|1[0-3]):[0-5]\d|14:00))?$/.exec(
            value,
        );
    if (!match || !match[1] || match[1] === '0000') return undefined;
    // 任意位数年份的闰年判断只需要末四位。
    const year = Number(match[1].slice(-4));
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
    const max = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][Number(match[2]) - 1];
    const day = Number(match[3]);
    return max !== undefined && day >= 1 && day <= max ? value : undefined;
}

/** s:ST_Guid 的字母限定为大写。 */
export function parseGuid(raw: string): string | undefined {
    const value = trimXmlWs(raw);
    return /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/.test(value)
        ? value
        : undefined;
}
