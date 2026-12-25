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
        expect(part.diagnostics).toEqual([]);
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

    it('逐项诊断缺失和空属性，仅将完整声明按原顺序加入关系图', () => {
        const path = '/xl/_rels/workbook.xml.rels';
        const xml = `<Relationships xmlns="${REL_NS}">
            <Relationship Id="a" Type="urn:a" Target="a.xml"/>
            <Relationship Type="urn:b" Target="b.xml"/>
            <Relationship Id="c" Type="urn:c"/>
            <Relationship Id="" Type="urn:d" Target="d.xml"/>
            <Relationship Id="e" Type="urn:e" Target=""/>
            <Relationship Id="f" Type="urn:f" Target="f.xml"/>
        </Relationships>`;
        const part = parseRelationships(strToU8(xml), path);
        expect(part.relationships.map((rel) => rel.id)).toEqual(['a', 'f']);
        expect(part.relationship('c')).toBeUndefined();
        expect(part.relationship('e')).toBeUndefined();
        expect(part.relationship('')).toBeUndefined();
        expect(part.relationship('f')).toBe(part.relationships[1]);
        const common = { code: 'MISSING_REQUIRED_ATTRIBUTE', path, element: 'Relationship' };
        const id = { ...common, attribute: 'Id', message: expect.stringContaining('Id') };
        const target = {
            ...common,
            attribute: 'Target',
            message: expect.stringContaining('Target'),
        };
        expect(part.diagnostics).toStrictEqual([
            id,
            target,
            { ...id, rawValue: '' },
            { ...target, rawValue: '' },
        ]);
        expect(part.xmlDocument().root.children()).toHaveLength(6);
    });

    it.each(['', 'Target=""'])('缺少目标的声明仍须检查重复 Id（%s）', (attr) => {
        const xml = `<Relationships xmlns="${REL_NS}">
            <Relationship Id="rId1" Type="urn:a" ${attr}/>
            <Relationship Id="rId1" Type="urn:b" Target="b.xml"/>
        </Relationships>`;
        expect(() => parseRelationships(strToU8(xml), '/_rels/.rels')).toThrowError(
            expect.objectContaining({ code: 'DUPLICATE_RELATIONSHIP_ID', path: '/_rels/.rels' }),
        );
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

    it('拒绝根元素或命名空间错误、畸形 XML、缺少类型、非法模式、路径越界和非法嵌套', () => {
        const invalidCases = [
            '<Relationships xmlns="urn:wrong"/>',
            '<Relationships><broken>',
            `<Wrong xmlns="${REL_NS}"/>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Type="urn:a"/></Wrong>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Target="a.xml"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Type=""/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Type="urn:a" TargetMode="Other"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Type="urn:a" Target="../../escape.xml"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Type="urn:a"><Nested/></Relationship></Relationships>`,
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
