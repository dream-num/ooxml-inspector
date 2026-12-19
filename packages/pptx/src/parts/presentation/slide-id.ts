import { parseUnsignedInt } from '../../common/xml-attr.js';

/** ST_SlideId，同时用于演示文稿的页引用和节内的页标识。 */
export function parseSlideId(raw: string): number | undefined {
    const id = parseUnsignedInt(raw);
    return id !== undefined && id >= 256 && id <= 2147483647 ? id : undefined;
}
