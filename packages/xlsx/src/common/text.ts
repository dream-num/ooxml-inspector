const XSTRING_ESCAPE_PATTERN = /_x([0-9A-Fa-f]{4})_/g;

/**
 * 按 ECMA-376 Part 1 §22.9.2.19（`ST_Xstring`）单趟解码 `_xHHHH_` 十六进制转义序列。
 * 单趟扫描保证 `_x005F_x000D_` 解码为字面量 `_x000D_` 而不会二次解码。
 */
export function decodeXstring(raw: string): string {
    if (!raw.includes('_x')) {
        return raw;
    }
    return raw.replace(XSTRING_ESCAPE_PATTERN, (_match, hex: string) =>
        String.fromCharCode(Number.parseInt(hex, 16)),
    );
}
