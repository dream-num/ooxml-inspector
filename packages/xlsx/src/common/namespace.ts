import type { XmlStartTag } from '@ooxml-inspector/xml';

/** Transitional SpreadsheetML 主命名空间。 */
export const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
/** Strict SpreadsheetML 主命名空间。 */
export const SPREADSHEET_STRICT_NS = 'http://purl.oclc.org/ooxml/spreadsheetml/main';

/** Transitional OfficeDocument 关系命名空间。 */
export const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** Strict OfficeDocument 关系命名空间。 */
export const OFFICE_REL_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

/** 判断命名空间 URI 是否为 Transitional 或 Strict SpreadsheetML 主命名空间。 */
export function isSpreadsheetNs(namespaceUri: string | undefined): boolean {
    return namespaceUri === SPREADSHEET_NS || namespaceUri === SPREADSHEET_STRICT_NS;
}

/** 判断流式开始标签是否为指定本地名的 SpreadsheetML 元素（兼容 Transitional 与 Strict）。 */
export function isSpreadsheetTag(tag: XmlStartTag, localName: string): boolean {
    return tag.name === localName && isSpreadsheetNs(tag.namespace);
}

/** 读取流式开始标签上的关系命名空间属性（如 `r:id`，兼容 Transitional 与 Strict）。 */
export function getRelTagAttr(tag: XmlStartTag, localName: string): string | undefined {
    return tag.attr(localName, OFFICE_REL_NS) ?? tag.attr(localName, OFFICE_REL_STRICT_NS);
}

/** 判断 OPC 关系类型 URI 是否匹配指定 Office 关系短名（如 `officeDocument`、`worksheet`）。 */
export function isOfficeRelType(relType: string, shortType: string): boolean {
    return (
        relType === `${OFFICE_REL_NS}/${shortType}` ||
        relType === `${OFFICE_REL_STRICT_NS}/${shortType}`
    );
}

export const X12AC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac';
export const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
export const X14AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';
export const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';

export const FEATURE_PROPERTY_NS =
    'http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag';
