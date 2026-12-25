import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OFFICE_REL_NS, SPREADSHEET_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { openWorkbook } from '../../../src/index.js';
import { PERSON_REL_TYPE, parsePersonsPart } from '../../../src/parts/persons/index.js';
import {
    THREADED_COMMENT_REL_TYPE,
    parseThreadedCommentsPart,
} from '../../../src/parts/threaded-comments/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const TC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';

const P1 = '{11111111-1111-1111-1111-111111111111}';
const P2 = '{22222222-2222-2222-2222-222222222222}';
const C1 = '{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}';
const C2 = '{BBBBBBBB-BBBB-BBBB-BBBB-BBBBBBBBBBBB}';
const M1 = '{CCCCCCCC-CCCC-CCCC-CCCC-CCCCCCCCCCCC}';

function makePart(path: string, xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        [path]: strToU8(xml),
    });
    const part = openPackage(archive).part(`/${path}`);
    if (part === undefined) {
        throw new Error(`missing part ${path}`);
    }
    return part;
}

function expectPersonsError(xml: string): void {
    try {
        parsePersonsPart(makePart('xl/persons/person.xml', xml));
        expect.unreachable(`expected INVALID_PERSONS for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe('INVALID_PERSONS');
    }
}

function expectThreadedError(xml: string, code = 'INVALID_THREADED_COMMENTS'): void {
    try {
        parseThreadedCommentsPart(makePart('xl/threadedComments/threadedComment1.xml', xml));
        expect.unreachable(`expected ${code} for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}

describe('parts/persons & parts/threaded-comments', () => {
    it('保留线程批注、人员和提及 GUID 的大小写，仅去除首尾 XML 空白', () => {
        const personId = '{4a73a60b-eafa-41cf-baf3-b061059d7a5c}';
        const id = C2.toLowerCase();
        const parentId = C1.replace('AAAA', 'aaaa');
        const mentionId = M1.toLowerCase();
        const persons = parsePersonsPart(
            makePart(
                'xl/persons/person.xml',
                `<personList xmlns="${TC_NS}"><person displayName="Alice" id=" ${personId} "/></personList>`,
            ),
        );
        expect(persons.persons[0]?.id).toBe(personId);
        expect(persons.diagnostics).toEqual([]);

        const comments = parseThreadedCommentsPart(
            makePart(
                'xl/threadedComments/threadedComment1.xml',
                `<ThreadedComments xmlns="${TC_NS}">
                    <threadedComment personId="${personId}" id=" ${id} " parentId="${parentId}">
                        <text>@Alice</text>
                        <mentions><mention mentionpersonId="${personId}" mentionId="${mentionId}" startIndex="0" length="6"/></mentions>
                    </threadedComment>
                </ThreadedComments>`,
            ),
        );
        expect(comments.threadedComments[0]).toMatchObject({
            personId,
            id,
            parentId,
            mentions: [{ mentionpersonId: personId, mentionId }],
        });
        expect(comments.diagnostics).toEqual([]);
    });

    it('仅大小写不同的人员或批注标识仍然重复', () => {
        const lower = C1.toLowerCase();
        expectPersonsError(
            `<personList xmlns="${TC_NS}"><person displayName="A" id="${C1}"/><person displayName="B" id="${lower}"/></personList>`,
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment id="${C1}"/><threadedComment id="${lower}"/></ThreadedComments>`,
        );
    });

    it.each([C1.slice(1, -1), C1.replace('AAAA-', 'aaa-'), C1.replace('A', 'g')])(
        '仍拒绝缺少花括号、分组错误或含非十六进制字符的 GUID %s',
        (id) => {
            expectPersonsError(
                `<personList xmlns="${TC_NS}"><person displayName="A" id="${id}"/></personList>`,
            );
            expectThreadedError(
                `<ThreadedComments xmlns="${TC_NS}"><threadedComment id="${id}"/></ThreadedComments>`,
            );
        },
    );

    it('faithfully parses PersonsPart & ThreadedCommentsPart and caches xmlDocument()', () => {
        const personsPart = makePart(
            'xl/persons/person.xml',
            `<personList xmlns="${TC_NS}">
                <person displayName="Alice_x0020_Lin" id="${P1}" userId="alice@example.com" providerId="None"/>
                <person displayName="Bob" id="${P2}"><extLst/></person>
                <extLst/>
            </personList>`,
        );
        const persons = parsePersonsPart(personsPart);
        expect(persons.path).toBe('/xl/persons/person.xml');
        expect(persons.rawPart).toBe(personsPart);
        expect(persons.persons).toEqual([
            {
                displayName: 'Alice Lin',
                id: P1,
                userId: 'alice@example.com',
                providerId: 'None',
            },
            {
                displayName: 'Bob',
                id: P2,
                userId: undefined,
                providerId: undefined,
            },
        ]);
        const pDoc = persons.xmlDocument();
        expect(pDoc.root.name).toBe('personList');
        expect(persons.xmlDocument()).toBe(pDoc);

        const tcPart = makePart(
            'xl/threadedComments/threadedComment1.xml',
            `<ThreadedComments xmlns="${TC_NS}">
                <threadedComment ref="a1" dT="2026-06-15T10:00:00.00" personId="${P1}" id="${C1}">
                    <text>Hi @Bob_x000A_Check this</text>
                    <mentions>
                        <mention mentionpersonId="${P2}" mentionId="${M1}" startIndex="3" length="4"/>
                    </mentions>
                    <extLst/>
                </threadedComment>
                <threadedComment ref="A1" dT="2026-06-15T10:05:00Z" personId="${P2}" id="${C2}" parentId="${C1}" done="1">
                    <text>Done</text>
                </threadedComment>
                <threadedComment ref="B2:C3" dT="2026-06-15T18:05:00+08:00"/>
                <extLst/>
            </ThreadedComments>`,
        );
        const tc = parseThreadedCommentsPart(tcPart);
        expect(tc.path).toBe('/xl/threadedComments/threadedComment1.xml');
        expect(tc.rawPart).toBe(tcPart);
        expect(tc.threadedComments).toEqual([
            {
                ref: 'A1',
                dT: '2026-06-15T10:00:00.00',
                personId: P1,
                id: C1,
                parentId: undefined,
                done: undefined,
                text: 'Hi @Bob\nCheck this',
                mentions: [
                    {
                        mentionpersonId: P2,
                        mentionId: M1,
                        startIndex: 3,
                        length: 4,
                    },
                ],
            },
            {
                ref: 'A1',
                dT: '2026-06-15T10:05:00Z',
                personId: P2,
                id: C2,
                parentId: C1,
                done: true,
                text: 'Done',
                mentions: [],
            },
            {
                ref: 'B2:C3',
                dT: '2026-06-15T18:05:00+08:00',
                personId: undefined,
                id: undefined,
                parentId: undefined,
                done: undefined,
                text: undefined,
                mentions: [],
            },
        ]);
        const tcDoc = tc.xmlDocument();
        expect(tcDoc.root.name).toBe('ThreadedComments');
        expect(tc.xmlDocument()).toBe(tcDoc);

        const multiSheetWb = openWorkbook(
            zipSync({
                '[Content_Types].xml': strToU8(
                    `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                ),
                '_rels/.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                ),
                'xl/workbook.xml': strToU8(
                    `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>`,
                ),
                'xl/_rels/workbook.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
                ),
                'xl/worksheets/sheet1.xml': strToU8(
                    `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                ),
                'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${THREADED_COMMENT_REL_TYPE}" Target="../threadedComments/threadedComment1.xml"/></Relationships>`,
                ),
                'xl/worksheets/sheet2.xml': strToU8(
                    `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                ),
                'xl/worksheets/_rels/sheet2.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${THREADED_COMMENT_REL_TYPE}" Target="../threadedComments/threadedComment2.xml"/></Relationships>`,
                ),
                'xl/threadedComments/threadedComment1.xml': strToU8(
                    `<ThreadedComments xmlns="${TC_NS}"><threadedComment ref="A1" id="${C1}"><text>On S1</text></threadedComment></ThreadedComments>`,
                ),
                'xl/threadedComments/threadedComment2.xml': strToU8(
                    `<ThreadedComments xmlns="${TC_NS}"><threadedComment ref="B1" id="${C2}"><text>On S2</text></threadedComment></ThreadedComments>`,
                ),
            }),
        );
        expect(
            multiSheetWb.worksheet('S1')?.parts.threadedComments()?.threadedComments[0]?.text,
        ).toBe('On S1');
        expect(
            multiSheetWb.worksheet('S2')?.parts.threadedComments()?.threadedComments[0]?.text,
        ).toBe('On S2');
    });

    it('fails fast on malformed persons, threadedComments, out-of-bounds mentions, and broken relationships', () => {
        expectPersonsError(`<notPersons xmlns="${TC_NS}"/>`);
        expectPersonsError(`<personList xmlns="${TC_NS}"><person id="${P1}"/></personList>`);
        expectPersonsError(
            `<personList xmlns="${TC_NS}"><person displayName="A" id="bad"/></personList>`,
        );
        expectPersonsError(
            `<personList xmlns="${TC_NS}"><person displayName="A" id="${P1}"/><person displayName="B" id="${P1}"/></personList>`,
        );
        expectPersonsError(
            `<personList xmlns="${TC_NS}"><extLst/><person displayName="A" id="${P1}"/></personList>`,
        );

        expectThreadedError(`<notTC xmlns="${TC_NS}"/>`);
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><extLst/><threadedComment/></ThreadedComments>`,
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment ref="bad"/></ThreadedComments>`,
            'INVALID_CELL_REF',
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment dT="2026-02-29T00:00:00Z"/></ThreadedComments>`,
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment dT="02026-06-15T10:00:00Z"/></ThreadedComments>`,
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment id="${C1}"/><threadedComment id="${C1}"/></ThreadedComments>`,
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment personId="not-guid"/></ThreadedComments>`,
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment done="yes"/></ThreadedComments>`,
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment><mentions/><text>a</text></threadedComment></ThreadedComments>`,
        );
        expectThreadedError(
            `<ThreadedComments xmlns="${TC_NS}"><threadedComment><text>abc</text><mentions><mention mentionpersonId="${P2}" mentionId="${M1}" startIndex="2" length="5"/></mentions></threadedComment></ThreadedComments>`,
        );

        const wb = openWorkbook(
            zipSync({
                '[Content_Types].xml': strToU8(
                    `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                ),
                '_rels/.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                ),
                'xl/workbook.xml': strToU8(
                    `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
                ),
                'xl/_rels/workbook.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${PERSON_REL_TYPE}" Target="persons/missing.xml"/></Relationships>`,
                ),
                'xl/worksheets/sheet1.xml': strToU8(
                    `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                ),
                'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${THREADED_COMMENT_REL_TYPE}" Target="../threadedComments/missing.xml"/></Relationships>`,
                ),
            }),
        );

        expect(() => wb.parts.persons()).toThrow(XlsxError);
        expect(() => wb.worksheetAt(0)?.parts.threadedComments()).toThrow(XlsxError);
    });
});
