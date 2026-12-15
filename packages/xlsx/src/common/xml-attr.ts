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

const MAX_UNSIGNED_INT = 0xffffffff;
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

/** 解析 `xsd:unsignedByte`（0–255，遵循 XSD 词法）。 */
export function parseUnsignedByte(raw: string): number | undefined {
    const n = parseUnsignedInt(raw);
    return n !== undefined && n <= 255 ? n : undefined;
}

/** 解析工作表大纲层级（`0`–`7`）。 */
export function parseOutlineLevel(raw: string): number | undefined {
    const n = parseUnsignedByte(raw);
    return n !== undefined && n <= 7 ? n : undefined;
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
