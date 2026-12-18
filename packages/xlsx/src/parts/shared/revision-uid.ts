import type { XmlStartTag } from '@ooxml-inspector/xml';

import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

const REVISION_NS = {
    xr: 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
    xr3: 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3',
    xr9: 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision9',
};
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

/** 表样式使用 xr9，表列使用 xr3，其他已支持的元素使用 xr（[MS-XLSX] §5.13、§5.15、§5.17）。 */
export function readRevisionUid(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
): string | undefined {
    const prefix = tag.name === 'tableStyle' ? 'xr9' : tag.name === 'tableColumn' ? 'xr3' : 'xr';
    const raw = tag.attr('uid', REVISION_NS[prefix]);
    if (raw === undefined) return undefined;
    const uid = trimXmlWs(raw);
    if (!GUID.test(uid)) {
        throw new XlsxError(errorCode, `Invalid ${prefix}:uid on <${tag.name}> in ${partPath}`, {
            path: partPath,
        });
    }
    return uid;
}
