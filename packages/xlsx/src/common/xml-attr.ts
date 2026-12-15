const POSITIVE_INT_PATTERN = /^[1-9][0-9]*$/;
const NON_NEGATIVE_INT_PATTERN = /^(?:0|[1-9][0-9]*)$/;

/** 解析严格正整数（1-based，无符号且在安全整数范围内）。 */
export function parsePositiveInt(raw: string): number | undefined {
    if (!POSITIVE_INT_PATTERN.test(raw)) {
        return undefined;
    }
    const n = Number(raw);
    return Number.isSafeInteger(n) && n >= 1 ? n : undefined;
}

/** 解析非负整数（0-based，无符号且在安全整数范围内）。 */
export function parseNonNegativeInt(raw: string): number | undefined {
    if (!NON_NEGATIVE_INT_PATTERN.test(raw)) {
        return undefined;
    }
    const n = Number(raw);
    return Number.isSafeInteger(n) && n >= 0 ? n : undefined;
}

/** 解析 `xsd:unsignedByte`（0–255）。 */
export function parseUnsignedByte(raw: string): number | undefined {
    const n = parseNonNegativeInt(raw);
    return n !== undefined && n <= 255 ? n : undefined;
}

/** 解析有限实数（`xsd:double`）。 */
export function parseFiniteNumber(raw: string): number | undefined {
    const trimmed = raw.trim();
    if (trimmed === '') {
        return undefined;
    }
    const n = Number(trimmed);
    return Number.isFinite(n) ? n : undefined;
}

/** 解析 `xsd:boolean`（`'1' | 'true'` 为 `true`，`'0' | 'false'` 为 `false`）。 */
export function parseXmlBoolean(raw: string): boolean | undefined {
    if (raw === '1' || raw === 'true') {
        return true;
    }
    if (raw === '0' || raw === 'false') {
        return false;
    }
    return undefined;
}
