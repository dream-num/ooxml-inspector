import { PartParseContext } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import { METADATA_NS, METADATA_STRICT_NS, type XmlPartModel } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import { parseGuid, trimXmlWs } from '../../common/xml-attr.js';
import { DocxError } from '../../errors.js';

/** 任意 XML 数据项及其可选属性 Part。 @public */
export interface CustomXmlItemPart extends XmlPartModel {
    readonly properties: CustomXmlPropertiesPart | undefined;
}

/** 数据项标识和 Schema 命名空间列表。省略列表与显式空列表分别保留。 @public */
export interface CustomXmlPropertiesPart extends XmlPartModel {
    readonly itemId: string;
    readonly schemaRefs: readonly string[] | undefined;
}

export function parseCustomXmlItem(part: Part): XmlPartModel {
    const bytes = part.bytes();
    readXmlBytes(bytes, (r) => {
        r.readRoot();
        r.skipElement();
    });
    return createXmlPartBase(part, bytes, new PartParseContext(part.path));
}

export function parseCustomXmlPropertiesPart(part: Part): CustomXmlPropertiesPart {
    const bytes = part.bytes();
    const path = part.path;
    function fail(message: string): never {
        throw new DocxError('INVALID_CUSTOM_XML', `${message} in ${path}`, { path });
    }
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ns = root.namespace;
        if (
            root.name !== 'datastoreItem' ||
            (ns !== METADATA_NS.ds && ns !== METADATA_STRICT_NS.ds)
        )
            fail('Expected <ds:datastoreItem>');
        const itemId = parseGuid(root.attr('itemID', ns) ?? '');
        if (itemId === undefined) fail('Missing or invalid ds:itemID');
        let schemaRefs: string[] | undefined;
        r.readChildren((tag) => {
            if (tag.namespace !== ns || tag.name !== 'schemaRefs' || schemaRefs)
                fail('Expected at most one <ds:schemaRefs>');
            const refs: string[] = [];
            r.readChildren((child) => {
                if (child.namespace !== ns || child.name !== 'schemaRef')
                    fail('Expected <ds:schemaRef>');
                const uri = child.attr('uri', ns);
                if (uri === undefined) fail('Missing ds:uri');
                refs.push(uri);
                const text = r.readSimpleText();
                if (text === undefined || trimXmlWs(text) !== '')
                    fail('Expected empty <ds:schemaRef>');
            });
            schemaRefs = refs;
        });
        return {
            ...createXmlPartBase(part, bytes, new PartParseContext(path)),
            itemId,
            schemaRefs,
        };
    });
}
