import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OpcError } from '../src/errors.js';
import { parseRelationships } from '../src/relationships.js';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

describe('parseRelationships', () => {
    it('parses package-level root relationships', () => {
        const xml = `<Relationships xmlns="${REL_NS}">
    <Relationship Id="rId1" Type="urn:example:main" Target="xl/workbook.xml"/>
    <Relationship Id="rId2" Type="urn:example:props" Target="/docProps/core.xml" TargetMode="Internal"/>
</Relationships>`;

        const rels = parseRelationships(strToU8(xml), null, '/_rels/.rels');
        expect(rels).toHaveLength(2);

        expect(rels[0]).toMatchObject({
            id: 'rId1',
            type: 'urn:example:main',
            target: 'xl/workbook.xml',
            targetMode: 'Internal',
            resolvedTarget: '/xl/workbook.xml',
        });
        expect(rels[0]?.rawXml.attr('Id')).toBe('rId1');

        expect(rels[1]?.resolvedTarget).toBe('/docProps/core.xml');
    });

    it('resolves relative internal targets and preserves External targets without resolving', () => {
        const xml = `<Relationships xmlns="${REL_NS}">
    <Relationship Id="rId1" Type="urn:example:drawing" Target="../drawings/drawing1.xml"/>
    <Relationship Id="rId2" Type="urn:example:link" Target="https://example.com/a?b=1" TargetMode="External"/>
</Relationships>`;

        const rels = parseRelationships(
            strToU8(xml),
            '/xl/worksheets/sheet1.xml',
            '/xl/worksheets/_rels/sheet1.xml.rels',
        );

        expect(rels[0]?.targetMode).toBe('Internal');
        expect(rels[0]?.resolvedTarget).toBe('/xl/drawings/drawing1.xml');

        expect(rels[1]?.targetMode).toBe('External');
        expect(rels[1]?.target).toBe('https://example.com/a?b=1');
        expect(rels[1]?.resolvedTarget).toBeUndefined();
    });

    it('rejects duplicate Id with DUPLICATE_RELATIONSHIP_ID', () => {
        const xml = `<Relationships xmlns="${REL_NS}">
    <Relationship Id="rId1" Type="urn:a" Target="a.xml"/>
    <Relationship Id="rId1" Type="urn:b" Target="b.xml"/>
</Relationships>`;

        try {
            parseRelationships(strToU8(xml), '/xl/workbook.xml', '/xl/_rels/workbook.xml.rels');
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('DUPLICATE_RELATIONSHIP_ID');
        }
    });

    it('rejects invalid namespace, missing attrs, invalid TargetMode, and escaping targets', () => {
        const invalidCases = [
            '<Relationships xmlns="urn:wrong"/>',
            '<Relationships><broken>',
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="urn:a"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="urn:a" Target="a.xml" TargetMode="Other"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="urn:a" Target="../../escape.xml"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Other/></Relationships>`,
        ];

        for (const xml of invalidCases) {
            try {
                parseRelationships(strToU8(xml), '/xl/workbook.xml', '/xl/_rels/workbook.xml.rels');
                expect.unreachable(`expected failure for: ${xml}`);
            } catch (err) {
                expect(err).toBeInstanceOf(OpcError);
                expect((err as OpcError).code).toBe('INVALID_RELS');
            }
        }
    });
});
