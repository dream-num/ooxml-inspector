import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { FEATURE_PROPERTY_NS, isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlToken } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { MC_NS } from '../shared/mce.js';

/** 单元格格式上的功能属性映射索引（[MS-XLSX] §2.6.238）。 @public */
export type XfExtension =
    | UnknownExtension
    | { readonly type: 'xfComplement'; readonly uri: string; readonly i: number };
/** 样式表差量格式上的功能属性映射索引（[MS-XLSX] §2.6.255）。 @public */
export type DxfExtension =
    | UnknownExtension
    | { readonly type: 'DXFComplement'; readonly uri: string; readonly i: number };

export function complementReader<T extends 'xfComplement' | 'DXFComplement'>(
    type: T,
    path: string,
) {
    const expected =
        type === 'xfComplement'
            ? '{C7286773-470A-42A8-94C5-96B5CB345126}'
            : '{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}';
    return (r: XmlReader, _tag: XmlStartTag, uri: string | undefined) => {
        if (uri === undefined || uri.toUpperCase() !== expected) return;
        const invalid = (reason: string) =>
            new XlsxError('INVALID_STYLES', `${reason} in ${path}`, { path });
        let i: number | undefined;
        let hasAlternate = false;
        r.readChildren((child) => {
            if (child.namespace === MC_NS && child.name === 'AlternateContent') {
                hasAlternate = true;
                return;
            }
            if (i !== undefined || child.namespace !== FEATURE_PROPERTY_NS || child.name !== type)
                throw invalid(`Expected exactly one <${type}>`);
            i = parseXmlToken(child.attr('i') ?? '', parseUnsignedInt);
            if (i === undefined) throw invalid(`Invalid or missing i on <${type}>`);
            r.readChildren((nested) => {
                if (nested.namespace === FEATURE_PROPERTY_NS || isSpreadsheetNs(nested.namespace))
                    throw invalid(`Unexpected <${nested.name}> in <${type}>`);
            });
        });
        if (i !== undefined) return { type, uri, i };
        if (hasAlternate) return null;
        throw invalid(`Missing <${type}>`);
    };
}
