import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader } from '@ooxml-inspector/xml';

import { createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { PptxError } from '../../errors.js';
import {
    DOC_PROPS_VT_NS,
    DOC_PROPS_VT_STRICT_NS,
    assertAttributes,
    parseStrictBoolean,
    parseStrictSignedInt,
    parseXmlBase64,
    readScalarText,
    readVectorElement,
} from './variant.js';
import type { DocPropVector } from './variant.js';

const EXTENDED_PROPS_NS =
    'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const EXTENDED_PROPS_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/extendedProperties';

/**
 * 扩展属性 Part（`docProps/app.xml`，ECMA-376 Part 1 §22.2 `CT_Properties`）的 1:1 忠实只读模型。
 * 字段名严格保留 OOXML 原始元素名；省略的元素保留 `undefined`，不补全默认值。
 * @public
 */
export interface ExtendedPropertiesPart extends XmlPartModel {
    readonly Template: string | undefined;
    readonly Manager: string | undefined;
    readonly Company: string | undefined;
    readonly Pages: number | undefined;
    readonly Words: number | undefined;
    readonly Characters: number | undefined;
    readonly PresentationFormat: string | undefined;
    readonly Lines: number | undefined;
    readonly Paragraphs: number | undefined;
    readonly Slides: number | undefined;
    readonly Notes: number | undefined;
    readonly TotalTime: number | undefined;
    readonly HiddenSlides: number | undefined;
    readonly MMClips: number | undefined;
    readonly ScaleCrop: boolean | undefined;
    readonly HeadingPairs: DocPropVector | undefined;
    readonly TitlesOfParts: DocPropVector | undefined;
    readonly LinksUpToDate: boolean | undefined;
    readonly CharactersWithSpaces: number | undefined;
    readonly SharedDoc: boolean | undefined;
    readonly HyperlinkBase: string | undefined;
    readonly HLinks: DocPropVector | undefined;
    readonly HyperlinksChanged: boolean | undefined;
    readonly DigSig: string | undefined;
    readonly Application: string | undefined;
    readonly AppVersion: string | undefined;
    readonly DocSecurity: number | undefined;
}

type PropertyName = Exclude<keyof ExtendedPropertiesPart, keyof XmlPartModel>;

/**
 * 流式解析 `docProps/app.xml` 为忠实的 {@link ExtendedPropertiesPart}。
 */
export function parseExtendedPropertiesPart(part: Part): ExtendedPropertiesPart {
    const bytes = part.bytes();
    const partPath = part.path;

    const values: { -readonly [K in PropertyName]: ExtendedPropertiesPart[K] } = {
        Template: undefined,
        Manager: undefined,
        Company: undefined,
        Pages: undefined,
        Words: undefined,
        Characters: undefined,
        PresentationFormat: undefined,
        Lines: undefined,
        Paragraphs: undefined,
        Slides: undefined,
        Notes: undefined,
        TotalTime: undefined,
        HiddenSlides: undefined,
        MMClips: undefined,
        ScaleCrop: undefined,
        HeadingPairs: undefined,
        TitlesOfParts: undefined,
        LinksUpToDate: undefined,
        CharactersWithSpaces: undefined,
        SharedDoc: undefined,
        HyperlinkBase: undefined,
        HLinks: undefined,
        HyperlinksChanged: undefined,
        DigSig: undefined,
        Application: undefined,
        AppVersion: undefined,
        DocSecurity: undefined,
    };

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (
            root.name !== 'Properties' ||
            (root.namespace !== EXTENDED_PROPS_NS && root.namespace !== EXTENDED_PROPS_STRICT_NS)
        ) {
            throw new PptxError(
                'INVALID_EXTENDED_PROPERTIES',
                `Expected root element <Properties> in extended-properties namespace in ${partPath}`,
                { path: partPath },
            );
        }
        assertAttributes(root, 'INVALID_EXTENDED_PROPERTIES', partPath);
        const rootNs = root.namespace;
        const vtNs = rootNs === EXTENDED_PROPS_STRICT_NS ? DOC_PROPS_VT_STRICT_NS : DOC_PROPS_VT_NS;

        r.readChildren((child) => {
            if (child.namespace !== rootNs) {
                throw new PptxError(
                    'INVALID_EXTENDED_PROPERTIES',
                    `Unexpected element <${child.name}> with namespace ${JSON.stringify(child.namespace)} in ${partPath}`,
                    { path: partPath },
                );
            }

            assertAttributes(child, 'INVALID_EXTENDED_PROPERTIES', partPath);
            const name = child.name;
            if (Object.hasOwn(values, name) && values[name as PropertyName] !== undefined) {
                throw new PptxError(
                    'INVALID_EXTENDED_PROPERTIES',
                    `Duplicate <${name}> element in ${partPath}`,
                    { path: partPath },
                );
            }
            switch (name) {
                case 'Template':
                case 'Manager':
                case 'Company':
                case 'PresentationFormat':
                case 'HyperlinkBase':
                case 'Application':
                case 'AppVersion':
                    values[name] = readScalarText(r, name, 'INVALID_EXTENDED_PROPERTIES', partPath);
                    return;
                case 'Pages':
                case 'Words':
                case 'Characters':
                case 'Lines':
                case 'Paragraphs':
                case 'Slides':
                case 'Notes':
                case 'TotalTime':
                case 'HiddenSlides':
                case 'MMClips':
                case 'CharactersWithSpaces':
                case 'DocSecurity':
                    values[name] = readExtInt(r, name, partPath);
                    return;
                case 'ScaleCrop':
                case 'LinksUpToDate':
                case 'SharedDoc':
                case 'HyperlinksChanged':
                    values[name] = readExtBool(r, name, partPath);
                    return;
                case 'HeadingPairs':
                case 'HLinks':
                    values[name] = readWrappedVector(r, vtNs, name, 'variant', partPath);
                    return;
                case 'TitlesOfParts':
                    values[name] = readWrappedVector(r, vtNs, name, 'lpstr', partPath);
                    return;
                case 'DigSig':
                    values[name] = readDigSig(r, vtNs, partPath);
                    return;
                default:
                    throw new PptxError(
                        'INVALID_EXTENDED_PROPERTIES',
                        `Unexpected element <${child.name}> in ${partPath}`,
                        { path: partPath },
                    );
            }
        });
    });

    return {
        ...createXmlPartBase(part, bytes),
        ...values,
    };
}

function readExtInt(r: XmlReader, name: string, partPath: string): number {
    return parseStrictSignedInt(
        readScalarText(r, name, 'INVALID_EXTENDED_PROPERTIES', partPath),
        -2147483648,
        2147483647,
        `<${name}>`,
        'INVALID_EXTENDED_PROPERTIES',
        partPath,
    );
}

function readExtBool(r: XmlReader, name: string, partPath: string): boolean {
    return parseStrictBoolean(
        readScalarText(r, name, 'INVALID_EXTENDED_PROPERTIES', partPath),
        `<${name}>`,
        'INVALID_EXTENDED_PROPERTIES',
        partPath,
    );
}

function readWrappedVector(
    r: XmlReader,
    vtNs: string,
    parentName: string,
    expectedBaseType: 'variant' | 'lpstr',
    partPath: string,
): DocPropVector {
    let vector: DocPropVector | undefined;
    r.readChildren((child) => {
        if (vector !== undefined) {
            throw new PptxError(
                'INVALID_EXTENDED_PROPERTIES',
                `<${parentName}> must contain exactly one <vt:vector> child in ${partPath}`,
                { path: partPath },
            );
        }
        vector = readVectorElement(r, child, vtNs, 'INVALID_EXTENDED_PROPERTIES', partPath);
    });
    if (vector === undefined) {
        throw new PptxError(
            'INVALID_EXTENDED_PROPERTIES',
            `<${parentName}> requires a <vt:vector> child in ${partPath}`,
            { path: partPath },
        );
    }
    if (vector.baseType !== expectedBaseType) {
        throw new PptxError(
            'INVALID_EXTENDED_PROPERTIES',
            `<${parentName}> requires <vt:vector baseType="${expectedBaseType}">, got ${JSON.stringify(vector.baseType)} in ${partPath}`,
            { path: partPath },
        );
    }
    return vector;
}

function readDigSig(r: XmlReader, vtNs: string, partPath: string): string {
    let blob: string | undefined;
    r.readChildren((child) => {
        if (blob !== undefined) {
            throw new PptxError(
                'INVALID_EXTENDED_PROPERTIES',
                `<DigSig> must contain exactly one <vt:blob> child in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.namespace !== vtNs || child.name !== 'blob') {
            throw new PptxError(
                'INVALID_EXTENDED_PROPERTIES',
                `Expected <vt:blob> inside <DigSig> in ${partPath}`,
                { path: partPath },
            );
        }
        assertAttributes(child, 'INVALID_EXTENDED_PROPERTIES', partPath);
        blob = parseXmlBase64(
            readScalarText(r, 'vt:blob', 'INVALID_EXTENDED_PROPERTIES', partPath),
            '<vt:blob>',
            'INVALID_EXTENDED_PROPERTIES',
            partPath,
        );
    });
    if (blob === undefined) {
        throw new PptxError(
            'INVALID_EXTENDED_PROPERTIES',
            `<DigSig> requires a <vt:blob> child in ${partPath}`,
            { path: partPath },
        );
    }
    return blob;
}
