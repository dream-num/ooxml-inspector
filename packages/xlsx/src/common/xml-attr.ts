/** 解析严格正整数（1-based，无符号且在安全整数范围内）。 */
export function parsePositiveInt(raw: string): number | undefined {
    const len = raw.length;
    if (len === 0) {
        return undefined;
    }
    const first = raw.charCodeAt(0);
    if (first < 49 || first > 57) {
        return undefined;
    }
    let n = first - 48;
    for (let i = 1; i < len; i++) {
        const ch = raw.charCodeAt(i);
        if (ch < 48 || ch > 57) {
            return undefined;
        }
        n = n * 10 + (ch - 48);
        if (!Number.isSafeInteger(n)) {
            return undefined;
        }
    }
    return n;
}

/** 解析非负整数（0-based，无符号且在安全整数范围内）。 */
export function parseNonNegativeInt(raw: string): number | undefined {
    const len = raw.length;
    if (len === 0) {
        return undefined;
    }
    const first = raw.charCodeAt(0);
    if (first === 48) {
        return len === 1 ? 0 : undefined;
    }
    if (first < 49 || first > 57) {
        return undefined;
    }
    let n = first - 48;
    for (let i = 1; i < len; i++) {
        const ch = raw.charCodeAt(i);
        if (ch < 48 || ch > 57) {
            return undefined;
        }
        n = n * 10 + (ch - 48);
        if (!Number.isSafeInteger(n)) {
            return undefined;
        }
    }
    return n;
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
