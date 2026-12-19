import type { XmlStartTag } from '@ooxml-inspector/xml';

/** Transitional PresentationML 主命名空间。 */
export const PRESENTATION_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main';
/** Strict PresentationML 主命名空间。 */
export const PRESENTATION_STRICT_NS = 'http://purl.oclc.org/ooxml/presentationml/main';

/** MS-PPTX §5.14 现代批注及其作者。 */
export const P188_NS = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main';

/** Transitional OfficeDocument 关系命名空间。 */
export const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** Strict OfficeDocument 关系命名空间。 */
export const OFFICE_REL_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

/** 判断命名空间 URI 是否为 Transitional 或 Strict PresentationML 主命名空间。 */
export function isPresentationNs(namespaceUri: string | undefined): namespaceUri is string {
    return namespaceUri === PRESENTATION_NS || namespaceUri === PRESENTATION_STRICT_NS;
}

/** 读取流式开始标签上的关系命名空间属性（如 `r:id`，兼容 Transitional 与 Strict）。 */
export function getRelTagAttr(tag: XmlStartTag, localName: string): string | undefined {
    return tag.attr(localName, OFFICE_REL_NS) ?? tag.attr(localName, OFFICE_REL_STRICT_NS);
}

/** 判断 OPC 关系类型 URI 是否匹配指定 Office 关系短名（如 `officeDocument`、`slide`）。 */
export function isOfficeRelType(relType: string, shortType: string): boolean {
    return (
        relType === `${OFFICE_REL_NS}/${shortType}` ||
        relType === `${OFFICE_REL_STRICT_NS}/${shortType}`
    );
}
