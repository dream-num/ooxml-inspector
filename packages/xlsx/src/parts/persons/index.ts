import type { Part } from '@ooxml-inspector/opc';
import { XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { XlsxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/** `[MS-XLSX]` `xl/persons/person.xml` 的工作簿隐式关系类型 URI。 */
export const PERSON_REL_TYPE = 'http://schemas.microsoft.com/office/2017/10/relationships/person';

const THREADED_COMMENTS_NS =
    'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const GUID_PATTERN = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

/**
 * 人员目录中的单个人员条目（`<person>`，`[MS-XLSX]` `CT_Person`）。
 * @public
 */
export interface Person {
    readonly displayName: string;
    readonly id: string;
    readonly userId: string | undefined;
    readonly providerId: string | undefined;
}

/**
 * 人员目录 Part（`xl/persons/person.xml`，`[MS-XLSX]` `CT_PersonList`）的 1:1 忠实只读模型。
 * @public
 */
export interface PersonsPart extends XmlPartModel {
    readonly persons: readonly Person[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 流式解析 `xl/persons/person.xml` 为忠实的 {@link PersonsPart}。
 */
export function parsePersonsPart(part: Part): PersonsPart {
    const bytes = part.bytes();
    const partPath = part.path;
    const persons: Person[] = [];
    let extLst: readonly UnknownExtension[] = [];
    const seenIds = new Set<string>();

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (root.name !== 'personList' || root.namespace !== THREADED_COMMENTS_NS) {
                throw new XlsxError(
                    'INVALID_PERSONS',
                    `Expected root element <personList xmlns="${THREADED_COMMENTS_NS}"> in ${partPath}`,
                    { path: partPath },
                );
            }

            let sawExtLst = false;

            r.readChildren((child) => {
                if (child.namespace !== THREADED_COMMENTS_NS) {
                    return;
                }
                if (child.name === 'person') {
                    if (sawExtLst) {
                        throw new XlsxError(
                            'INVALID_PERSONS',
                            `<person> cannot appear after <extLst> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    const person = readPerson(child, partPath);
                    if (seenIds.has(person.id)) {
                        throw new XlsxError(
                            'INVALID_PERSONS',
                            `Duplicate person id ${JSON.stringify(person.id)} in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    seenIds.add(person.id);

                    let sawPersonExtLst = false;
                    r.readChildren((sub) => {
                        if (sub.namespace !== THREADED_COMMENTS_NS) {
                            return;
                        }
                        if (sub.name === 'extLst' && !sawPersonExtLst) {
                            sawPersonExtLst = true;
                            return;
                        }
                        throw new XlsxError(
                            'INVALID_PERSONS',
                            `Unexpected element <${sub.name}> inside <person> in ${partPath}`,
                            { path: partPath },
                        );
                    });

                    persons.push(person);
                    return;
                }
                if (child.name === 'extLst' && !sawExtLst) {
                    sawExtLst = true;
                    extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_PERSONS', partPath);
                    return;
                }
                throw new XlsxError(
                    'INVALID_PERSONS',
                    `Unexpected element <${child.name}> in <personList> in ${partPath}`,
                    { path: partPath },
                );
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new XlsxError('INVALID_PERSONS', `Invalid persons XML: ${err.message}`, {
                path: partPath,
                cause: err,
            });
        }
        throw err;
    }

    return {
        path: partPath,
        rawPart: part,
        persons,
        extLst,
        diagnostics: EMPTY_DIAGNOSTICS,
        xmlDocument: createLazyXmlDocument(bytes),
    };
}

function readPerson(tag: XmlStartTag, partPath: string): Person {
    const rawDisplayName = tag.attr('displayName');
    if (rawDisplayName === undefined) {
        throw new XlsxError(
            'INVALID_PERSONS',
            `Missing required displayName attribute on <person> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawId = tag.attr('id');
    if (rawId === undefined) {
        throw new XlsxError(
            'INVALID_PERSONS',
            `Missing required id attribute on <person> in ${partPath}`,
            { path: partPath },
        );
    }
    const id = rawId.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
    if (!GUID_PATTERN.test(id)) {
        throw new XlsxError(
            'INVALID_PERSONS',
            `Invalid GUID id ${JSON.stringify(rawId)} on <person> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawUserId = tag.attr('userId');
    const rawProviderId = tag.attr('providerId');

    return {
        displayName: decodeXstring(rawDisplayName),
        id,
        userId: rawUserId !== undefined ? decodeXstring(rawUserId) : undefined,
        providerId: rawProviderId !== undefined ? decodeXstring(rawProviderId) : undefined,
    };
}
