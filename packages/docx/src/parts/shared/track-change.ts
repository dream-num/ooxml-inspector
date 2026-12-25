import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseDateTime, parseDecimalId } from '../../common/xml-attr.js';
import { type WordHost, invalid, optional, readEmpty, readSequence, required } from './reader.js';

/** CT_TrackChange 的修订信息。编号保留符号和前导零，作者可显式为空串。 @public */
export interface TrackChange {
    readonly id: string;
    readonly author?: string;
    readonly date?: string;
}

export function readAttribution(host: WordHost, tag: XmlStartTag) {
    const author = tag.attr('author', host.ns);
    const date = optional(host, tag, 'date', parseDateTime);
    return {
        ...(author !== undefined && { author }),
        ...(date !== undefined && { date }),
    };
}

export function readTrackChange(host: WordHost, tag: XmlStartTag): TrackChange {
    return { id: required(host, tag, 'id', parseDecimalId), ...readAttribution(host, tag) };
}

export function readEmptyTrackChange(r: XmlReader, host: WordHost, tag: XmlStartTag): TrackChange {
    const change = readTrackChange(host, tag);
    readEmpty(r, host, tag.name);
    return change;
}

/** 变更容器只接受对应的旧属性或网格。仅 CT_SectPrChange 允许省略快照。 */
export function readSnapshot<T>(
    r: XmlReader,
    host: WordHost,
    name: 'sectPr',
    read: () => T,
): T | undefined;
export function readSnapshot<T>(
    r: XmlReader,
    host: WordHost,
    name: 'pPr' | 'rPr' | 'tblPr' | 'trPr' | 'tcPr' | 'tblGrid',
    read: () => T,
): T;
export function readSnapshot<T>(
    r: XmlReader,
    host: WordHost,
    name: string,
    read: () => T,
): T | undefined {
    let snapshot: T | undefined;
    readSequence(
        r,
        host,
        `${name}Change`,
        [name],
        () => {
            snapshot = read();
        },
        { complete: true },
    );
    if (snapshot === undefined && name !== 'sectPr')
        invalid(host, `Missing <w:${name}> in <w:${name}Change>`);
    return snapshot;
}
