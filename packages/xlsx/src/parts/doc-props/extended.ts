import type { Part } from '@ooxml-inspector/opc';
import { XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader } from '@ooxml-inspector/xml';

import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import {
    DOC_PROPS_VT_NS,
    DOC_PROPS_VT_STRICT_NS,
    parseStrictBoolean,
    parseStrictSignedInt,
    parseXmlBase64,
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

/**
 * 流式解析 `docProps/app.xml` 为忠实的 {@link ExtendedPropertiesPart}。
 */
export function parseExtendedPropertiesPart(part: Part): ExtendedPropertiesPart {
    const bytes = part.bytes();
    const partPath = part.path;

    let Template: string | undefined;
    let Manager: string | undefined;
    let Company: string | undefined;
    let Pages: number | undefined;
    let Words: number | undefined;
    let Characters: number | undefined;
    let PresentationFormat: string | undefined;
    let Lines: number | undefined;
    let Paragraphs: number | undefined;
    let Slides: number | undefined;
    let Notes: number | undefined;
    let TotalTime: number | undefined;
    let HiddenSlides: number | undefined;
    let MMClips: number | undefined;
    let ScaleCrop: boolean | undefined;
    let HeadingPairs: DocPropVector | undefined;
    let TitlesOfParts: DocPropVector | undefined;
    let LinksUpToDate: boolean | undefined;
    let CharactersWithSpaces: number | undefined;
    let SharedDoc: boolean | undefined;
    let HyperlinkBase: string | undefined;
    let HLinks: DocPropVector | undefined;
    let HyperlinksChanged: boolean | undefined;
    let DigSig: string | undefined;
    let Application: string | undefined;
    let AppVersion: string | undefined;
    let DocSecurity: number | undefined;

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (
                root.name !== 'Properties' ||
                (root.namespace !== EXTENDED_PROPS_NS &&
                    root.namespace !== EXTENDED_PROPS_STRICT_NS)
            ) {
                throw new XlsxError(
                    'INVALID_EXTENDED_PROPERTIES',
                    `Expected root element <Properties> in extended-properties namespace in ${partPath}`,
                    { path: partPath },
                );
            }
            const rootNs = root.namespace;
            const vtNs =
                rootNs === EXTENDED_PROPS_STRICT_NS ? DOC_PROPS_VT_STRICT_NS : DOC_PROPS_VT_NS;

            r.readChildren((child) => {
                if (child.namespace !== rootNs) {
                    throw new XlsxError(
                        'INVALID_EXTENDED_PROPERTIES',
                        `Unexpected element <${child.name}> with namespace ${JSON.stringify(child.namespace)} in ${partPath}`,
                        { path: partPath },
                    );
                }

                switch (child.name) {
                    case 'Template':
                        assertUnique(Template, 'Template', partPath);
                        Template = r.readText();
                        return;
                    case 'Manager':
                        assertUnique(Manager, 'Manager', partPath);
                        Manager = r.readText();
                        return;
                    case 'Company':
                        assertUnique(Company, 'Company', partPath);
                        Company = r.readText();
                        return;
                    case 'Pages':
                        assertUnique(Pages, 'Pages', partPath);
                        Pages = readExtInt(r, 'Pages', partPath);
                        return;
                    case 'Words':
                        assertUnique(Words, 'Words', partPath);
                        Words = readExtInt(r, 'Words', partPath);
                        return;
                    case 'Characters':
                        assertUnique(Characters, 'Characters', partPath);
                        Characters = readExtInt(r, 'Characters', partPath);
                        return;
                    case 'PresentationFormat':
                        assertUnique(PresentationFormat, 'PresentationFormat', partPath);
                        PresentationFormat = r.readText();
                        return;
                    case 'Lines':
                        assertUnique(Lines, 'Lines', partPath);
                        Lines = readExtInt(r, 'Lines', partPath);
                        return;
                    case 'Paragraphs':
                        assertUnique(Paragraphs, 'Paragraphs', partPath);
                        Paragraphs = readExtInt(r, 'Paragraphs', partPath);
                        return;
                    case 'Slides':
                        assertUnique(Slides, 'Slides', partPath);
                        Slides = readExtInt(r, 'Slides', partPath);
                        return;
                    case 'Notes':
                        assertUnique(Notes, 'Notes', partPath);
                        Notes = readExtInt(r, 'Notes', partPath);
                        return;
                    case 'TotalTime':
                        assertUnique(TotalTime, 'TotalTime', partPath);
                        TotalTime = readExtInt(r, 'TotalTime', partPath);
                        return;
                    case 'HiddenSlides':
                        assertUnique(HiddenSlides, 'HiddenSlides', partPath);
                        HiddenSlides = readExtInt(r, 'HiddenSlides', partPath);
                        return;
                    case 'MMClips':
                        assertUnique(MMClips, 'MMClips', partPath);
                        MMClips = readExtInt(r, 'MMClips', partPath);
                        return;
                    case 'ScaleCrop':
                        assertUnique(ScaleCrop, 'ScaleCrop', partPath);
                        ScaleCrop = readExtBool(r, 'ScaleCrop', partPath);
                        return;
                    case 'HeadingPairs':
                        assertUnique(HeadingPairs, 'HeadingPairs', partPath);
                        HeadingPairs = readWrappedVector(
                            r,
                            vtNs,
                            'HeadingPairs',
                            'variant',
                            partPath,
                        );
                        return;
                    case 'TitlesOfParts':
                        assertUnique(TitlesOfParts, 'TitlesOfParts', partPath);
                        TitlesOfParts = readWrappedVector(
                            r,
                            vtNs,
                            'TitlesOfParts',
                            'lpstr',
                            partPath,
                        );
                        return;
                    case 'LinksUpToDate':
                        assertUnique(LinksUpToDate, 'LinksUpToDate', partPath);
                        LinksUpToDate = readExtBool(r, 'LinksUpToDate', partPath);
                        return;
                    case 'CharactersWithSpaces':
                        assertUnique(CharactersWithSpaces, 'CharactersWithSpaces', partPath);
                        CharactersWithSpaces = readExtInt(r, 'CharactersWithSpaces', partPath);
                        return;
                    case 'SharedDoc':
                        assertUnique(SharedDoc, 'SharedDoc', partPath);
                        SharedDoc = readExtBool(r, 'SharedDoc', partPath);
                        return;
                    case 'HyperlinkBase':
                        assertUnique(HyperlinkBase, 'HyperlinkBase', partPath);
                        HyperlinkBase = r.readText();
                        return;
                    case 'HLinks':
                        assertUnique(HLinks, 'HLinks', partPath);
                        HLinks = readWrappedVector(r, vtNs, 'HLinks', 'variant', partPath);
                        return;
                    case 'HyperlinksChanged':
                        assertUnique(HyperlinksChanged, 'HyperlinksChanged', partPath);
                        HyperlinksChanged = readExtBool(r, 'HyperlinksChanged', partPath);
                        return;
                    case 'DigSig':
                        assertUnique(DigSig, 'DigSig', partPath);
                        DigSig = readDigSig(r, vtNs, partPath);
                        return;
                    case 'Application':
                        assertUnique(Application, 'Application', partPath);
                        Application = r.readText();
                        return;
                    case 'AppVersion':
                        assertUnique(AppVersion, 'AppVersion', partPath);
                        AppVersion = r.readText();
                        return;
                    case 'DocSecurity':
                        assertUnique(DocSecurity, 'DocSecurity', partPath);
                        DocSecurity = readExtInt(r, 'DocSecurity', partPath);
                        return;
                    default:
                        throw new XlsxError(
                            'INVALID_EXTENDED_PROPERTIES',
                            `Unexpected element <${child.name}> in ${partPath}`,
                            { path: partPath },
                        );
                }
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new XlsxError(
                'INVALID_EXTENDED_PROPERTIES',
                `Invalid extended properties XML: ${err.message}`,
                { path: partPath, cause: err },
            );
        }
        throw err;
    }

    return {
        path: partPath,
        rawPart: part,
        Template,
        Manager,
        Company,
        Pages,
        Words,
        Characters,
        PresentationFormat,
        Lines,
        Paragraphs,
        Slides,
        Notes,
        TotalTime,
        HiddenSlides,
        MMClips,
        ScaleCrop,
        HeadingPairs,
        TitlesOfParts,
        LinksUpToDate,
        CharactersWithSpaces,
        SharedDoc,
        HyperlinkBase,
        HLinks,
        HyperlinksChanged,
        DigSig,
        Application,
        AppVersion,
        DocSecurity,
        diagnostics: EMPTY_DIAGNOSTICS,
        xmlDocument: createLazyXmlDocument(bytes),
    };
}

function assertUnique(current: unknown, name: string, partPath: string): void {
    if (current !== undefined) {
        throw new XlsxError(
            'INVALID_EXTENDED_PROPERTIES',
            `Duplicate <${name}> element in ${partPath}`,
            { path: partPath },
        );
    }
}

function readExtInt(r: XmlReader, name: string, partPath: string): number {
    return parseStrictSignedInt(
        r.readText(),
        -2147483648,
        2147483647,
        `<${name}>`,
        'INVALID_EXTENDED_PROPERTIES',
        partPath,
    );
}

function readExtBool(r: XmlReader, name: string, partPath: string): boolean {
    return parseStrictBoolean(r.readText(), `<${name}>`, 'INVALID_EXTENDED_PROPERTIES', partPath);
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
            throw new XlsxError(
                'INVALID_EXTENDED_PROPERTIES',
                `<${parentName}> must contain exactly one <vt:vector> child in ${partPath}`,
                { path: partPath },
            );
        }
        vector = readVectorElement(r, child, vtNs, 'INVALID_EXTENDED_PROPERTIES', partPath);
    });
    if (vector === undefined) {
        throw new XlsxError(
            'INVALID_EXTENDED_PROPERTIES',
            `<${parentName}> requires a <vt:vector> child in ${partPath}`,
            { path: partPath },
        );
    }
    if (vector.baseType !== expectedBaseType) {
        throw new XlsxError(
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
            throw new XlsxError(
                'INVALID_EXTENDED_PROPERTIES',
                `<DigSig> must contain exactly one <vt:blob> child in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.namespace !== vtNs || child.name !== 'blob') {
            throw new XlsxError(
                'INVALID_EXTENDED_PROPERTIES',
                `Expected <vt:blob> inside <DigSig> in ${partPath}`,
                { path: partPath },
            );
        }
        blob = parseXmlBase64(r.readText(), '<vt:blob>', 'INVALID_EXTENDED_PROPERTIES', partPath);
    });
    if (blob === undefined) {
        throw new XlsxError(
            'INVALID_EXTENDED_PROPERTIES',
            `<DigSig> requires a <vt:blob> child in ${partPath}`,
            { path: partPath },
        );
    }
    return blob;
}
