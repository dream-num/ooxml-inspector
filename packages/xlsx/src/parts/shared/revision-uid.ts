import type { XmlStartTag } from '@ooxml-inspector/xml';

import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

const XR = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
const XR3 = 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3';
const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

/** 工作表、表格、自动筛选和命名样式使用 xr，表列使用 xr3（[MS-XLSX] §5.15、§5.17）。 */
export function readRevisionUid(
    tag: XmlStartTag,
    partPath: string,
    errorCode: XlsxErrorCode,
): string | undefined {
    const column = tag.name === 'tableColumn';
    const raw = tag.attr('uid', column ? XR3 : XR);
    if (raw === undefined) return undefined;
    const uid = trimXmlWs(raw);
    if (!GUID.test(uid)) {
        throw new XlsxError(
            errorCode,
            `Invalid ${column ? 'xr3' : 'xr'}:uid on <${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    return uid;
}
