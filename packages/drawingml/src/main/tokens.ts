import type { XmlStartTag } from '@ooxml-inspector/xml';
import { trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';

export const RECT_ALIGNMENTS = ['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br'] as const;

export function readToken<T extends string>(
    tag: XmlStartTag,
    name: string,
    values: readonly T[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const token = trimXmlWs(raw);
    const value = values.find((v) => v === token);
    if (value === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Invalid ${name} ${JSON.stringify(raw)} on <a:${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    return value;
}
