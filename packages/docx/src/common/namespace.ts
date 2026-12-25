import type { PartDiagnostic } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

export const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const WORD_STRICT_NS = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
export const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
export const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';
export const W16CID_NS = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
export const W16CEX_NS = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
export const W16_NS = 'http://schemas.microsoft.com/office/word/2018/wordml';
export const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const MATH_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/math';
export const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
export const WPG_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
export const WNE_NS = 'http://schemas.microsoft.com/office/word/2006/wordml';
export const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
export const WP_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing';
export const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
export const PIC_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/picture';
export const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const OFFICE_REL_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
export const FOOTNOTES_REL = `${OFFICE_REL_NS}/footnotes`;
export const FOOTNOTES_STRICT_REL = `${OFFICE_REL_STRICT_NS}/footnotes`;
export const ENDNOTES_REL = `${OFFICE_REL_NS}/endnotes`;
export const ENDNOTES_STRICT_REL = `${OFFICE_REL_STRICT_NS}/endnotes`;
export const OFFICE_DOCUMENT_REL_TYPE = `${OFFICE_REL_NS}/officeDocument`;
export const OFFICE_DOCUMENT_STRICT_REL_TYPE = `${OFFICE_REL_STRICT_NS}/officeDocument`;

/**
 * WordprocessingML XML Part 共享的只读契约。
 * @public
 */
export interface XmlPartModel {
    /** 规范化 OPC 路径。 */
    readonly path: string;
    readonly rawPart: Part;
    /** 仅包含此 Part 的非致命诊断。 */
    readonly diagnostics: readonly PartDiagnostic[];
    /** 首次调用时构建完整 XML Tree，成功后复用同一实例。 */
    xmlDocument(): XmlDocument;
}

function metadataNamespaces(strict: boolean) {
    const base = strict
        ? 'http://purl.oclc.org/ooxml/officeDocument'
        : 'http://schemas.openxmlformats.org/officeDocument/2006';
    const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const extended = strict ? 'extendedProperties' : 'extended-properties';
    const custom = strict ? 'customProperties' : 'custom-properties';
    return {
        ds: `${base}/customXml`,
        ep: `${base}/${extended}`,
        cp: `${base}/${custom}`,
        vt: `${base}/docPropsVTypes`,
        fontTableRel: `${rel}/fontTable`,
        customXmlRel: `${rel}/customXml`,
        customXmlPropsRel: `${rel}/customXmlProps`,
        extendedPropertiesRel: `${rel}/${extended}`,
        customPropertiesRel: `${rel}/${custom}`,
    };
}
export const METADATA_NS = metadataNamespaces(false);
export const METADATA_STRICT_NS = metadataNamespaces(true);
