import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseDecimalId } from '../../common/xml-attr.js';
import { type WordHost, oneOf, optional, readEmpty, required } from './reader.js';

/** 块级或行内的批注范围边界，不校验配对关系。 @public */
export interface CommentRangeMarker {
    readonly type: 'commentRangeStart' | 'commentRangeEnd';
    readonly id: string;
    readonly displacedByCustomXml?: 'next' | 'prev';
}

export function readCommentRangeMarker(
    r: XmlReader,
    host: WordHost,
    tag: XmlStartTag,
    type: CommentRangeMarker['type'],
): CommentRangeMarker {
    const id = required(host, tag, 'id', parseDecimalId);
    const displacedByCustomXml = optional(
        host,
        tag,
        'displacedByCustomXml',
        oneOf(['next', 'prev']),
    );
    readEmpty(r, host, type);
    return displacedByCustomXml === undefined ? { type, id } : { type, id, displacedByCustomXml };
}
