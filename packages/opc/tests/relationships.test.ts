import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OpcError } from '../src/errors.js';
import { parseRelationships } from '../src/relationships.js';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

describe('parseRelationships', () => {
    it('faithfully preserves raw Relationship attributes (including omitted TargetMode) and lazy xmlDocument()', () => {
        const xml = `<Relationships xmlns="${REL_NS}">
    <Relationship Id="rId1" Type="urn:example:main" Target="xl/workbook.xml"/>
    <Relationship Id="rId2" Type="urn:example:props" Target="/docProps/core.xml" TargetMode="Internal"/>
    <Relationship Id="rId3" Type="urn:example:link" Target="https://example.com/a?b=1" TargetMode="External"/>
</Relationships>`;

        const bytes = strToU8(xml);
        const part = parseRelationships(bytes, '/_rels/.rels');
        bytes.fill(0);

        expect(part.path).toBe('/_rels/.rels');
        expect(part.relationships).toEqual([
            {
                id: 'rId1',
                type: 'urn:example:main',
                target: 'xl/workbook.xml',
                targetMode: undefined,
            },
            {
                id: 'rId2',
                type: 'urn:example:props',
                target: '/docProps/core.xml',
                targetMode: 'Internal',
            },
            {
                id: 'rId3',
                type: 'urn:example:link',
                target: 'https://example.com/a?b=1',
                targetMode: 'External',
            },
        ]);
        expect(part.relationship('rId2')).toEqual(part.relationships[1]);
        expect(part.relationship('missing')).toBeUndefined();

        const raw = part.xmlDocument();
        expect(raw.root.name).toBe('Relationships');
        expect(part.xmlDocument()).toBe(raw);
    });

    it('rejects duplicate Id with DUPLICATE_RELATIONSHIP_ID', () => {
        const xml = `<Relationships xmlns="${REL_NS}">
    <Relationship Id="rId1" Type="urn:a" Target="a.xml"/>
    <Relationship Id="rId1" Type="urn:b" Target="b.xml"/>
</Relationships>`;

        try {
            parseRelationships(strToU8(xml), '/xl/_rels/workbook.xml.rels');
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('DUPLICATE_RELATIONSHIP_ID');
        }
    });

    it('rejects invalid namespace, malformed XML, missing attrs, invalid TargetMode, and nested elements', () => {
        const invalidCases = [
            '<Relationships xmlns="urn:wrong"/>',
            '<Relationships><broken>',
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="urn:a"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="urn:a" Target="a.xml" TargetMode="Other"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Other/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="urn:a" Target="a.xml"><Nested/></Relationship></Relationships>`,
        ];

        for (const xml of invalidCases) {
            try {
                parseRelationships(strToU8(xml), '/xl/_rels/workbook.xml.rels');
                expect.unreachable(`expected failure for: ${xml}`);
            } catch (err) {
                expect(err).toBeInstanceOf(OpcError);
                expect((err as OpcError).code).toBe('INVALID_RELS');
            }
        }
    });
});
