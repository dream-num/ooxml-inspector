import { XmlDocument, XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';

import { OpcError } from './errors.js';
import type { Part } from './package.js';

/** ECMA-376 Part 2 §11.1 Core Properties 根关系类型 URI。 */
export const CORE_PROPERTIES_REL_TYPE =
    'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';

const CP_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const DC_NS = 'http://purl.org/dc/elements/1.1/';
const DCTERMS_NS = 'http://purl.org/dc/terms/';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const XSI_NS = 'http://www.w3.org/2001/XMLSchema-instance';

const W3CDTF_PATTERN =
    /^(\d{4})(?:-(\d{2})(?:-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(Z|[+-]\d{2}:\d{2}))?)?)?$/;

const XSD_DATETIME_PATTERN =
    /^(-?\d{4,})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?(Z|[+-]\d{2}:\d{2})?$/;

/**
 * ECMA-376 Part 2 §11 核心属性（`docProps/core.xml`）的 1:1 忠实只读模型。
 * 省略的元素严格保留 `undefined`，不补全默认值。
 * @public
 */
export interface CoreProperties {
    readonly path: string;
    readonly rawPart: Part;
    readonly category: string | undefined;
    readonly contentStatus: string | undefined;
    readonly created: string | undefined;
    readonly creator: string | undefined;
    readonly description: string | undefined;
    readonly identifier: string | undefined;
    readonly keywords: string | undefined;
    readonly language: string | undefined;
    readonly lastModifiedBy: string | undefined;
    readonly lastPrinted: string | undefined;
    readonly modified: string | undefined;
    readonly revision: string | undefined;
    readonly subject: string | undefined;
    readonly title: string | undefined;
    readonly version: string | undefined;
    /** 首次调用时按需解析并缓存该核心属性文件的完整 `XmlDocument`。 */
    xmlDocument(): XmlDocument;
}

/**
 * 流式解析 OPC Core Properties Part（`docProps/core.xml`）为忠实的 `CoreProperties`。
 */
export function parseCoreProperties(part: Part): CoreProperties {
    const bytes = part.bytes();
    const partPath = part.path;

    let category: string | undefined;
    let contentStatus: string | undefined;
    let created: string | undefined;
    let creator: string | undefined;
    let description: string | undefined;
    let identifier: string | undefined;
    let keywords: string | undefined;
    let language: string | undefined;
    let lastModifiedBy: string | undefined;
    let lastPrinted: string | undefined;
    let modified: string | undefined;
    let revision: string | undefined;
    let subject: string | undefined;
    let title: string | undefined;
    let version: string | undefined;

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (root.name !== 'coreProperties' || root.namespace !== CP_NS) {
                throw new OpcError(
                    'INVALID_CORE_PROPERTIES',
                    `Expected root element <coreProperties xmlns="${CP_NS}"> in ${partPath}`,
                    { path: partPath },
                );
            }
            forbidLangAndXsiType(root, 'cp:coreProperties', partPath, true, true);

            r.readChildren((child) => {
                if (child.namespace === CP_NS) {
                    switch (child.name) {
                        case 'category':
                            assertNotDuplicate(category, 'cp:category', partPath);
                            forbidLangAndXsiType(child, 'cp:category', partPath, true, true);
                            category = r.readText();
                            return;
                        case 'contentStatus':
                            assertNotDuplicate(contentStatus, 'cp:contentStatus', partPath);
                            forbidLangAndXsiType(child, 'cp:contentStatus', partPath, true, true);
                            contentStatus = r.readText();
                            return;
                        case 'keywords':
                            assertNotDuplicate(keywords, 'cp:keywords', partPath);
                            // ECMA-376 Part 2 §11.4 [M4.4-M4.5]: xml:lang 允许在 keywords 上，xsi:type 禁止
                            forbidLangAndXsiType(child, 'cp:keywords', partPath, false, true);
                            keywords = r.collectText();
                            return;
                        case 'lastModifiedBy':
                            assertNotDuplicate(lastModifiedBy, 'cp:lastModifiedBy', partPath);
                            forbidLangAndXsiType(child, 'cp:lastModifiedBy', partPath, true, true);
                            lastModifiedBy = r.readText();
                            return;
                        case 'lastPrinted': {
                            assertNotDuplicate(lastPrinted, 'cp:lastPrinted', partPath);
                            forbidLangAndXsiType(child, 'cp:lastPrinted', partPath, true, true);
                            const raw = r.readText().replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
                            if (!isValidXsdDateTime(raw)) {
                                throw new OpcError(
                                    'INVALID_CORE_PROPERTIES',
                                    `Invalid xsd:dateTime ${JSON.stringify(raw)} on <cp:lastPrinted> in ${partPath}`,
                                    { path: partPath },
                                );
                            }
                            lastPrinted = raw;
                            return;
                        }
                        case 'revision':
                            assertNotDuplicate(revision, 'cp:revision', partPath);
                            forbidLangAndXsiType(child, 'cp:revision', partPath, true, true);
                            revision = r.readText();
                            return;
                        case 'version':
                            assertNotDuplicate(version, 'cp:version', partPath);
                            forbidLangAndXsiType(child, 'cp:version', partPath, true, true);
                            version = r.readText();
                            return;
                    }
                }
                if (child.namespace === DC_NS) {
                    switch (child.name) {
                        case 'creator':
                            assertNotDuplicate(creator, 'dc:creator', partPath);
                            forbidLangAndXsiType(child, 'dc:creator', partPath, true, true);
                            creator = r.readText();
                            return;
                        case 'description':
                            assertNotDuplicate(description, 'dc:description', partPath);
                            forbidLangAndXsiType(child, 'dc:description', partPath, true, true);
                            description = r.readText();
                            return;
                        case 'identifier':
                            assertNotDuplicate(identifier, 'dc:identifier', partPath);
                            forbidLangAndXsiType(child, 'dc:identifier', partPath, true, true);
                            identifier = r.readText();
                            return;
                        case 'language':
                            assertNotDuplicate(language, 'dc:language', partPath);
                            forbidLangAndXsiType(child, 'dc:language', partPath, true, true);
                            language = r.readText();
                            return;
                        case 'subject':
                            assertNotDuplicate(subject, 'dc:subject', partPath);
                            forbidLangAndXsiType(child, 'dc:subject', partPath, true, true);
                            subject = r.readText();
                            return;
                        case 'title':
                            assertNotDuplicate(title, 'dc:title', partPath);
                            forbidLangAndXsiType(child, 'dc:title', partPath, true, true);
                            title = r.readText();
                            return;
                    }
                }
                if (child.namespace === DCTERMS_NS) {
                    if (child.name === 'created') {
                        assertNotDuplicate(created, 'dcterms:created', partPath);
                        forbidLangAndXsiType(child, 'dcterms:created', partPath, true, false);
                        created = readW3cdtf(child, r.readText(), 'dcterms:created', partPath);
                        return;
                    }
                    if (child.name === 'modified') {
                        assertNotDuplicate(modified, 'dcterms:modified', partPath);
                        forbidLangAndXsiType(child, 'dcterms:modified', partPath, true, false);
                        modified = readW3cdtf(child, r.readText(), 'dcterms:modified', partPath);
                        return;
                    }
                }

                throw new OpcError(
                    'INVALID_CORE_PROPERTIES',
                    `Unexpected element <${child.name}> in ${partPath}`,
                    { path: partPath },
                );
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new OpcError(
                'INVALID_CORE_PROPERTIES',
                `Invalid core properties XML: ${err.message}`,
                { path: partPath, cause: err },
            );
        }
        throw err;
    }

    const snapshot = bytes.slice();
    let cachedXmlDocument: XmlDocument | undefined;

    return {
        path: partPath,
        rawPart: part,
        category,
        contentStatus,
        created,
        creator,
        description,
        identifier,
        keywords,
        language,
        lastModifiedBy,
        lastPrinted,
        modified,
        revision,
        subject,
        title,
        version,
        xmlDocument(): XmlDocument {
            if (cachedXmlDocument === undefined) {
                cachedXmlDocument = XmlDocument.parseBytes(snapshot);
            }
            return cachedXmlDocument;
        },
    };
}

function forbidLangAndXsiType(
    tag: XmlStartTag,
    elemName: string,
    partPath: string,
    forbidLang: boolean,
    forbidXsiType: boolean,
): void {
    if (forbidLang && tag.attr('lang', XML_NS) !== undefined) {
        throw new OpcError(
            'INVALID_CORE_PROPERTIES',
            `xml:lang is not allowed on <${elemName}> in ${partPath}`,
            { path: partPath },
        );
    }
    if (forbidXsiType && tag.attr('type', XSI_NS) !== undefined) {
        throw new OpcError(
            'INVALID_CORE_PROPERTIES',
            `xsi:type is not allowed on <${elemName}> in ${partPath}`,
            { path: partPath },
        );
    }
}

function readW3cdtf(tag: XmlStartTag, rawText: string, elemName: string, partPath: string): string {
    const xsiType = tag.attr('type', XSI_NS);
    if (xsiType === undefined) {
        throw new OpcError(
            'INVALID_CORE_PROPERTIES',
            `Missing required xsi:type="dcterms:W3CDTF" on <${elemName}> in ${partPath}`,
            { path: partPath },
        );
    }
    const trimmedType = xsiType.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
    const colonIdx = trimmedType.indexOf(':');
    const typePrefix = colonIdx === -1 ? undefined : trimmedType.slice(0, colonIdx);
    const localType = colonIdx === -1 ? trimmedType : trimmedType.slice(colonIdx + 1);
    if (localType !== 'W3CDTF' || typePrefix !== tag.prefix) {
        throw new OpcError(
            'INVALID_CORE_PROPERTIES',
            `Unsupported xsi:type ${JSON.stringify(xsiType)} on <${elemName}> in ${partPath}`,
            { path: partPath },
        );
    }
    const trimmed = rawText.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
    if (!isValidW3cdtf(trimmed)) {
        throw new OpcError(
            'INVALID_CORE_PROPERTIES',
            `Invalid W3CDTF date ${JSON.stringify(rawText)} on <${elemName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return trimmed;
}

function isValidW3cdtf(value: string): boolean {
    const m = W3CDTF_PATTERN.exec(value);
    if (m === null) {
        return false;
    }
    const year = Number(m[1]);
    const monthStr = m[2];
    const dayStr = m[3];
    const hourStr = m[4];
    const minStr = m[5];
    const secStr = m[6];
    const tzStr = m[8];

    if (monthStr !== undefined) {
        const month = Number(monthStr);
        if (month < 1 || month > 12) return false;
        if (dayStr !== undefined) {
            const day = Number(dayStr);
            if (!isValidCalendarDay(year, month, day)) return false;
        }
    }
    if (hourStr !== undefined && minStr !== undefined) {
        const hour = Number(hourStr);
        const min = Number(minStr);
        if (hour > 23 || min > 59) return false;
        if (secStr !== undefined && Number(secStr) > 59) return false;
        if (tzStr !== undefined && !isValidTimezone(tzStr)) return false;
    }
    return true;
}

function isValidXsdDateTime(value: string): boolean {
    const m = XSD_DATETIME_PATTERN.exec(value);
    if (m === null) {
        return false;
    }
    const year = Number(m[1]);
    const month = Number(m[2]);
    const day = Number(m[3]);
    const hour = Number(m[4]);
    const min = Number(m[5]);
    const sec = Number(m[6]);
    const frac = m[7];
    const tz = m[8];

    if (year === 0 || month < 1 || month > 12 || !isValidCalendarDay(year, month, day)) {
        return false;
    }
    if (hour === 24) {
        if (min !== 0 || sec !== 0 || (frac !== undefined && /[^0]/.test(frac))) {
            return false;
        }
    } else if (hour > 23 || min > 59 || sec > 59) {
        return false;
    }
    if (tz !== undefined && !isValidTimezone(tz)) {
        return false;
    }
    return true;
}

function isValidCalendarDay(year: number, month: number, day: number): boolean {
    if (day < 1) return false;
    const isLeap = (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
    const maxDays = [31, isLeap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    const limit = maxDays[month - 1];
    return limit !== undefined && day <= limit;
}

function isValidTimezone(tz: string): boolean {
    if (tz === 'Z') return true;
    const h = Number(tz.slice(1, 3));
    const m = Number(tz.slice(4, 6));
    if (m > 59) return false;
    if (h > 14 || (h === 14 && m !== 0)) return false;
    return true;
}

function assertNotDuplicate(current: unknown, elemName: string, partPath: string): void {
    if (current !== undefined) {
        throw new OpcError(
            'INVALID_CORE_PROPERTIES',
            `Duplicate <${elemName}> element in ${partPath}`,
            { path: partPath },
        );
    }
}
