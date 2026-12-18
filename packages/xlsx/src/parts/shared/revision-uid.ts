import type { XmlStartTag } from '@ooxml-inspector/xml';

import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

const UID_NAMESPACES = {
    xr: 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
    xr2: 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
    xr3: 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3',
    xr9: 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision9',
    xr16: 'http://schemas.microsoft.com/office/spreadsheetml/2017/revision16',
} as const;
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

/** 按宿主元素选择修订标识的命名空间（[MS-XLSX] §5.13、§5.15–5.17、§5.29）。 */
export function readRevisionUid(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
): string | undefined {
    let prefix: keyof typeof UID_NAMESPACES = 'xr';
    if (tag.name === 'workbookView') prefix = 'xr2';
    if (tag.name === 'tableColumn') prefix = 'xr3';
    if (tag.name === 'tableStyle') prefix = 'xr9';
    if (tag.name === 'queryTable' || tag.name === 'connection') prefix = 'xr16';
    const raw = tag.attr('uid', UID_NAMESPACES[prefix]);
    if (raw === undefined) return undefined;
    const uid = trimXmlWs(raw);
    if (!GUID.test(uid)) {
        throw new XlsxError(errorCode, `Invalid ${prefix}:uid on <${tag.name}> in ${partPath}`, {
            path: partPath,
        });
    }
    return uid;
}
