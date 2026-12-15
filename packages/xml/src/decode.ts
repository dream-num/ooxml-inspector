import { XmlError } from './errors.js';

const UTF8_DECODER = new TextDecoder('utf-8', { fatal: true });

/** 按严格 UTF-8 解码 XML 字节流；遇到非法字节序列时抛出 `XmlError('INVALID_UTF8')`。 */
export function decodeXmlBytes(bytes: Uint8Array): string {
    try {
        return UTF8_DECODER.decode(bytes);
    } catch (err) {
        const detail = err instanceof Error ? err.message : String(err);
        throw new XmlError('INVALID_UTF8', `XML is not valid UTF-8: ${detail}`);
    }
}

/** 剥离前导 UTF-8 BOM 并拦截全空白/空文档（抛出 `XmlError('EMPTY_DOCUMENT')`）。 */
export function normalizeXmlSource(rawSource: string): string {
    const source =
        rawSource.length > 0 && rawSource.charCodeAt(0) === 0xfeff ? rawSource.slice(1) : rawSource;
    if (isWhitespaceOnly(source)) {
        throw new XmlError('EMPTY_DOCUMENT', 'XML document is empty');
    }
    return source;
}

function isWhitespaceOnly(source: string): boolean {
    for (let i = 0; i < source.length; i++) {
        const code = source.charCodeAt(i);
        if (code !== 32 && code !== 9 && code !== 10 && code !== 13) {
            return false;
        }
    }
    return true;
}
