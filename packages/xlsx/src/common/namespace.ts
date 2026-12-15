import type { XmlNode, XmlStartTag } from '@ooxml-inspector/xml';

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

/** 判断节点是否为指定本地名的 SpreadsheetML 元素（兼容 Transitional 与 Strict）。 */
export function isSpreadsheetNode(node: XmlNode, localName: string): boolean {
    return node.name === localName && isSpreadsheetNs(node.namespace);
}

/** 查找首个匹配的 SpreadsheetML 直系子元素（兼容 Transitional 与 Strict）。 */
export function spreadsheetChild(parent: XmlNode, localName: string): XmlNode | undefined {
    const first = parent.child(localName);
    if (first === undefined) {
        return undefined;
    }
    if (isSpreadsheetNs(first.namespace)) {
        return first;
    }
    for (const child of parent.children()) {
        if (isSpreadsheetNode(child, localName)) {
            return child;
        }
    }
    return undefined;
}

/** 查找全部匹配的 SpreadsheetML 直系子元素（兼容 Transitional 与 Strict）。 */
export function spreadsheetChildren(parent: XmlNode, localName: string): XmlNode[] {
    const out: XmlNode[] = [];
    parent.forEachChild((child) => {
        if (isSpreadsheetNode(child, localName)) {
            out.push(child);
        }
    });
    return out;
}

/** 读取节点上的关系命名空间属性（如 `r:id`，兼容 Transitional 与 Strict）。 */
export function getRelAttr(node: XmlNode, localName: string): string | undefined {
    return node.attr(localName, OFFICE_REL_NS) ?? node.attr(localName, OFFICE_REL_STRICT_NS);
}

/** 判断 OPC 关系类型 URI 是否匹配指定 Office 关系短名（如 `officeDocument`、`worksheet`）。 */
export function isOfficeRelType(relType: string, shortType: string): boolean {
    return (
        relType === `${OFFICE_REL_NS}/${shortType}` ||
        relType === `${OFFICE_REL_STRICT_NS}/${shortType}`
    );
}
