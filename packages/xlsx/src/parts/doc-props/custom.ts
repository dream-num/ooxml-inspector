import type { Part } from '@ooxml-inspector/opc';
import { XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import {
    DOC_PROPS_VT_NS,
    DOC_PROPS_VT_STRICT_NS,
    parseStrictSignedInt,
    parseXmlGuid,
    readVariantElement,
} from './variant.js';
import type { DocPropVariant } from './variant.js';

const CUSTOM_PROPS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const CUSTOM_PROPS_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/customProperties';

/**
 * 单个自定义文档属性（`<property>`，ECMA-376 Part 1 §22.3.2.2 `CT_Property`）。
 * @public
 */
export interface CustomProperty {
    readonly fmtid: string;
    readonly pid: number;
    readonly name: string | undefined;
    readonly linkTarget: string | undefined;
    readonly value: DocPropVariant;
}

/**
 * 自定义属性 Part（`docProps/custom.xml`，ECMA-376 Part 1 §22.3 `CT_Properties`）的 1:1 忠实只读模型。
 * @public
 */
export interface CustomPropertiesPart extends XmlPartModel {
    readonly properties: readonly CustomProperty[];
}

/**
 * 流式解析 `docProps/custom.xml` 为忠实的 {@link CustomPropertiesPart}。
 */
export function parseCustomPropertiesPart(part: Part): CustomPropertiesPart {
    const bytes = part.bytes();
    const partPath = part.path;
    const properties: CustomProperty[] = [];
    const seenFmtPid = new Set<string>();

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (
                root.name !== 'Properties' ||
                (root.namespace !== CUSTOM_PROPS_NS && root.namespace !== CUSTOM_PROPS_STRICT_NS)
            ) {
                throw new XlsxError(
                    'INVALID_CUSTOM_PROPERTIES',
                    `Expected root element <Properties> in custom-properties namespace in ${partPath}`,
                    { path: partPath },
                );
            }
            const rootNs = root.namespace;
            const vtNs =
                rootNs === CUSTOM_PROPS_STRICT_NS ? DOC_PROPS_VT_STRICT_NS : DOC_PROPS_VT_NS;

            r.readChildren((child) => {
                if (child.namespace !== rootNs || child.name !== 'property') {
                    throw new XlsxError(
                        'INVALID_CUSTOM_PROPERTIES',
                        `Unexpected element <${child.name}> in ${partPath}`,
                        { path: partPath },
                    );
                }
                const prop = readCustomProperty(r, child, vtNs, partPath);
                const key = `${prop.fmtid}:${prop.pid}`;
                if (seenFmtPid.has(key)) {
                    throw new XlsxError(
                        'INVALID_CUSTOM_PROPERTIES',
                        `Duplicate custom property pid (${prop.pid}) for fmtid ${prop.fmtid} in ${partPath}`,
                        { path: partPath },
                    );
                }
                seenFmtPid.add(key);
                properties.push(prop);
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new XlsxError(
                'INVALID_CUSTOM_PROPERTIES',
                `Invalid custom properties XML: ${err.message}`,
                { path: partPath, cause: err },
            );
        }
        throw err;
    }

    return {
        path: partPath,
        rawPart: part,
        properties,
        diagnostics: EMPTY_DIAGNOSTICS,
        xmlDocument: createLazyXmlDocument(bytes),
    };
}

function readCustomProperty(
    r: XmlReader,
    tag: XmlStartTag,
    vtNs: string,
    partPath: string,
): CustomProperty {
    const rawFmtid = tag.attr('fmtid');
    if (rawFmtid === undefined) {
        throw new XlsxError(
            'INVALID_CUSTOM_PROPERTIES',
            `Missing required fmtid attribute on <property> in ${partPath}`,
            { path: partPath },
        );
    }
    const fmtid = parseXmlGuid(rawFmtid, '<property fmtid>', 'INVALID_CUSTOM_PROPERTIES', partPath);

    const rawPid = tag.attr('pid');
    if (rawPid === undefined) {
        throw new XlsxError(
            'INVALID_CUSTOM_PROPERTIES',
            `Missing required pid attribute on <property> in ${partPath}`,
            { path: partPath },
        );
    }
    const pid = parseStrictSignedInt(
        rawPid,
        2,
        2147483647,
        '<property pid>',
        'INVALID_CUSTOM_PROPERTIES',
        partPath,
    );

    const name = tag.attr('name');
    const linkTarget = tag.attr('linkTarget');

    let value: DocPropVariant | undefined;
    r.readChildren((child) => {
        if (value !== undefined) {
            throw new XlsxError(
                'INVALID_CUSTOM_PROPERTIES',
                `<property> must contain exactly one variant value element in ${partPath}`,
                { path: partPath },
            );
        }
        value = readVariantElement(r, child, vtNs, 'INVALID_CUSTOM_PROPERTIES', partPath, false);
    });

    if (value === undefined) {
        throw new XlsxError(
            'INVALID_CUSTOM_PROPERTIES',
            `<property> requires a variant value child element in ${partPath}`,
            { path: partPath },
        );
    }

    return { fmtid, pid, name, linkTarget, value };
}
