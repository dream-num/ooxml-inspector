import { PartParseContext } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, readXmlBytes } from '@ooxml-inspector/xml';
import { METADATA_NS, METADATA_STRICT_NS, type XmlPartModel } from '../../common/namespace.js';
import { createXmlPartBase } from '../../common/part-base.js';
import { parseGuid } from '../../common/xml-attr.js';
import { DocxError } from '../../errors.js';
import {
    type DocPropVariant,
    type DocPropVector,
    type PropertyHost,
    booleanValue,
    fail,
    integer,
    readValue,
    simpleText,
} from './variant.js';

/** 单个自定义文档属性，保留书签链接与缓存值。 @public */
export interface CustomProperty {
    readonly fmtid: string;
    readonly pid: number;
    readonly name: string | undefined;
    readonly linkTarget: string | undefined;
    readonly value: DocPropVariant;
}

/** 自定义文档属性，按声明顺序读取。 @public */
export interface CustomPropertiesPart extends XmlPartModel {
    readonly properties: readonly CustomProperty[];
}

const strings = [
    'Template',
    'Manager',
    'Company',
    'PresentationFormat',
    'HyperlinkBase',
    'Application',
    'AppVersion',
] as const;
const integers = [
    'Pages',
    'Words',
    'Characters',
    'Lines',
    'Paragraphs',
    'Slides',
    'Notes',
    'TotalTime',
    'HiddenSlides',
    'MMClips',
    'CharactersWithSpaces',
    'DocSecurity',
] as const;
const booleans = ['ScaleCrop', 'LinksUpToDate', 'SharedDoc', 'HyperlinksChanged'] as const;
const vectors = ['HeadingPairs', 'HLinks', 'TitlesOfParts'] as const;
type AppFields = Partial<
    Record<(typeof strings)[number] | 'DigSig', string> &
        Record<(typeof integers)[number], number> &
        Record<(typeof booleans)[number], boolean> &
        Record<(typeof vectors)[number], DocPropVector>
>;

/** 扩展文档属性，字段保留元素名称和大小写，不重算统计值。 @public */
export interface AppPropertiesPart extends XmlPartModel, Readonly<AppFields> {}

function readRoot(r: XmlReader, path: string, kind: 'ep' | 'cp') {
    const root = r.readRoot();
    const code = kind === 'ep' ? 'INVALID_APP_PROPERTIES' : 'INVALID_CUSTOM_PROPERTIES';
    const ns = root.namespace;
    if (root.name !== 'Properties' || (ns !== METADATA_NS[kind] && ns !== METADATA_STRICT_NS[kind]))
        throw new DocxError(code, `Expected <${kind}:Properties> in ${path}`, { path });
    const host: PropertyHost = {
        path,
        code,
        vt: ns === METADATA_NS[kind] ? METADATA_NS.vt : METADATA_STRICT_NS.vt,
    };
    return { host, ns };
}

export function parseCustomPropertiesPart(part: Part): CustomPropertiesPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const { host, ns } = readRoot(r, part.path, 'cp');
        const properties: CustomProperty[] = [];
        r.readChildren((tag) => {
            if (tag.namespace !== ns || tag.name !== 'property') fail(host, 'Expected <property>');
            properties.push({
                fmtid: parseGuid(tag.attr('fmtid') ?? '') ?? fail(host, 'Missing or invalid fmtid'),
                pid: integer(host, tag.attr('pid'), 'pid'),
                name: tag.attr('name'),
                linkTarget: tag.attr('linkTarget'),
                value: readValue(r, host),
            });
        });
        return { ...createXmlPartBase(part, bytes, new PartParseContext(part.path)), properties };
    });
}

function includes<T extends string>(names: readonly T[], name: string): name is T {
    return names.some((key) => key === name);
}

export function parseAppPropertiesPart(part: Part): AppPropertiesPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const { host, ns } = readRoot(r, part.path, 'ep');
        const fields: AppFields = {};
        r.readChildren((tag) => {
            const name = tag.name;
            if (tag.namespace !== ns || Object.hasOwn(fields, name))
                fail(host, `Unexpected or duplicate <${name}>`);
            if (includes(strings, name)) fields[name] = simpleText(r, host, name);
            else if (includes(integers, name))
                fields[name] = integer(host, simpleText(r, host, name), name);
            else if (includes(booleans, name))
                fields[name] = booleanValue(host, simpleText(r, host, name));
            else if (includes(vectors, name)) {
                const value = readValue(r, host);
                if (value.type !== 'vector') fail(host, `Expected <vt:vector> in <${name}>`);
                fields[name] = value;
            } else if (name === 'DigSig') {
                const value = readValue(r, host);
                if (value.type !== 'blob') fail(host, 'Expected <vt:blob> in <DigSig>');
                fields.DigSig = value.value;
            } else fail(host, `Unexpected <${name}>`);
        });
        return { ...createXmlPartBase(part, bytes, new PartParseContext(part.path)), ...fields };
    });
}
