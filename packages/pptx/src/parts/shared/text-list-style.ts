import { DrawingMlError, readDrawingTextListStyle } from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { PptxError } from '../../errors.js';
import type { PptxErrorCode } from '../../errors.js';

export function readTextListStyle(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    code: PptxErrorCode,
    path: string,
) {
    try {
        return readDrawingTextListStyle(r, tag, dmlNs, 'INVALID_DRAWING', path);
    } catch (err) {
        if (!(err instanceof DrawingMlError)) throw err;
        throw new PptxError(code, err.message, { path, cause: err });
    }
}
