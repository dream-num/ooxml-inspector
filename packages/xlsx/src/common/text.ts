import type { XmlNode, XmlReader } from '@ooxml-inspector/xml';

import { isSpreadsheetNode, isSpreadsheetNs, isSpreadsheetTag } from './namespace.js';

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

/**
 * 通过 `XmlReader` 流式读取 `<si>`（共享字符串项）或 `<is>`（内联字符串）的正文文本：
 * - 按文档顺序拼接直系 `<t>` 与富文本 `<r>/<t>`；
 * - 未匹配子元素（含 `<rPh>` 东亚注音与 `<phoneticPr>`）由 `readChildren` 自动跳过；
 * - 对提取到的 `<t>` 文本应用 `ST_Xstring` 单趟解码。
 */
export function readRichText(r: XmlReader): string {
    let out = '';
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        if (child.name === 't') {
            out += decodeXstring(r.readText());
        } else if (child.name === 'r') {
            r.readChildren((runChild) => {
                if (isSpreadsheetTag(runChild, 't')) {
                    out += decodeXstring(r.readText());
                }
            });
        }
    });
    return out;
}

/**
 * 从 `<si>`（共享字符串项）或 `<is>`（内联字符串）提取正文文本：
 * - 支持直系 `<t>` 与富文本 `<r>/<t>` 按顺序拼接；
 * - 显式忽略 `<rPh>` 东亚注音节点与 `<phoneticPr>`；
 * - 对提取到的 `<t>` 文本应用 `ST_Xstring` 解码。
 */
export function extractRichText(container: XmlNode): string {
    let out = '';
    container.forEachChild((child) => {
        if (isSpreadsheetNode(child, 't')) {
            out += decodeXstring(child.text());
        } else if (isSpreadsheetNode(child, 'r')) {
            child.forEachChild((runChild) => {
                if (isSpreadsheetNode(runChild, 't')) {
                    out += decodeXstring(runChild.text());
                }
            });
        }
    });
    return out;
}
