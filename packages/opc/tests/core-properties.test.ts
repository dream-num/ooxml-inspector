import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { CORE_PROPERTIES_REL_TYPE } from '../src/core-properties.js';
import { OpcError } from '../src/errors.js';
import { openPackage } from '../src/package.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CP_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const DC_NS = 'http://purl.org/dc/elements/1.1/';
const DCTERMS_NS = 'http://purl.org/dc/terms/';
const XSI_NS = 'http://www.w3.org/2001/XMLSchema-instance';

function makePkgWithCore(coreXml: string, relsXml?: string) {
    return openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            '_rels/.rels': strToU8(
                relsXml ??
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${CORE_PROPERTIES_REL_TYPE}" Target="docProps/core.xml"/></Relationships>`,
            ),
            'docProps/core.xml': strToU8(coreXml),
        }),
    );
}

describe('opc/core-properties (Package.coreProperties)', () => {
    it('faithfully parses all 15 Core Properties elements, mixed <cp:keywords>, and caches lazy xmlDocument()', () => {
        const pkg = makePkgWithCore(
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dc="${DC_NS}" xmlns:dcterms="${DCTERMS_NS}" xmlns:xsi="${XSI_NS}">
                <cp:category>Reports</cp:category>
                <cp:contentStatus>Final</cp:contentStatus>
                <dcterms:created xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created>
                <dc:creator>Alice</dc:creator>
                <dc:description>Annual summary</dc:description>
                <dc:identifier>ID-001</dc:identifier>
                <cp:keywords>finance, <cp:value xml:lang="en-US">q4</cp:value></cp:keywords>
                <dc:language>zh-CN</dc:language>
                <cp:lastModifiedBy>Bob</cp:lastModifiedBy>
                <cp:lastPrinted>2026-02-01T10:00:00Z</cp:lastPrinted>
                <dcterms:modified xsi:type="dcterms:W3CDTF">2026-03-04T05:06:07.500+08:00</dcterms:modified>
                <cp:revision>3</cp:revision>
                <dc:subject>Budget</dc:subject>
                <dc:title>2026 Plan</dc:title>
                <cp:version>1.2</cp:version>
            </cp:coreProperties>`,
        );

        const core = pkg.coreProperties();
        expect(core).toBeDefined();
        expect(pkg.coreProperties()).toBe(core);
        expect(core?.path).toBe('/docProps/core.xml');
        expect(core?.rawPart).toBe(pkg.part('/docProps/core.xml'));
        expect(core).toMatchObject({
            category: 'Reports',
            contentStatus: 'Final',
            created: '2026-01-02T03:04:05Z',
            creator: 'Alice',
            description: 'Annual summary',
            identifier: 'ID-001',
            keywords: 'finance, q4',
            language: 'zh-CN',
            lastModifiedBy: 'Bob',
            lastPrinted: '2026-02-01T10:00:00Z',
            modified: '2026-03-04T05:06:07.500+08:00',
            revision: '3',
            subject: 'Budget',
            title: '2026 Plan',
            version: '1.2',
        });

        const doc = core?.xmlDocument();
        expect(doc?.root.name).toBe('coreProperties');
        expect(core?.xmlDocument()).toBe(doc);
    });

    it('returns undefined when core-properties relationship is absent and preserves omitted elements as undefined', () => {
        const noCorePkg = openPackage(
            zipSync({
                '[Content_Types].xml': strToU8(`<Types xmlns="${CT_NS}"/>`),
            }),
        );
        expect(noCorePkg.coreProperties()).toBeUndefined();

        const emptyCore = makePkgWithCore(
            `<cp:coreProperties xmlns:cp="${CP_NS}"/>`,
        ).coreProperties();
        expect(emptyCore?.title).toBeUndefined();
        expect(emptyCore?.keywords).toBeUndefined();
        expect(emptyCore?.modified).toBeUndefined();
    });

    it('rejects malformed coreProperties XML, duplicates, unknown elements, bad dates, and invalid relationships', () => {
        const badXmlCases = [
            `<notCore xmlns="${CP_NS}"/>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}"><cp:unknown>x</cp:unknown></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dc="${DC_NS}"><dc:title>a</dc:title><dc:title>b</dc:title></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}"><cp:lastPrinted>not-a-date</cp:lastPrinted></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}"><cp:lastPrinted>2026-04-31T10:00:00Z</cp:lastPrinted></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}"><cp:lastPrinted>2026-02-01T10:00:00+15:00</cp:lastPrinted></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dcterms="${DCTERMS_NS}" xmlns:xsi="${XSI_NS}"><dcterms:created xsi:type="dcterms:W3CDTF">bad-date</dcterms:created></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dcterms="${DCTERMS_NS}" xmlns:xsi="${XSI_NS}"><dcterms:created xsi:type="dcterms:W3CDTF">2025-02-29</dcterms:created></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dcterms="${DCTERMS_NS}"><dcterms:created>2026-01-01</dcterms:created></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dcterms="${DCTERMS_NS}" xmlns:other="urn:other" xmlns:xsi="${XSI_NS}"><dcterms:created xsi:type="other:W3CDTF">2026-01-01</dcterms:created></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dcterms="${DCTERMS_NS}" xmlns:xsi="${XSI_NS}"><dcterms:modified xsi:type="dcterms:Other">2026-01-01</dcterms:modified></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dc="${DC_NS}"><dc:title xml:lang="fr">Titre</dc:title></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dc="${DC_NS}" xmlns:xsi="${XSI_NS}"><dc:creator xsi:type="xs:string">Alice</dc:creator></cp:coreProperties>`,
            `<cp:coreProperties xmlns:cp="${CP_NS}"><unclosed>`,
        ];

        for (const xml of badXmlCases) {
            try {
                makePkgWithCore(xml).coreProperties();
                expect.unreachable(`expected INVALID_CORE_PROPERTIES for ${xml}`);
            } catch (err) {
                expect(err).toBeInstanceOf(OpcError);
                expect((err as OpcError).code).toBe('INVALID_CORE_PROPERTIES');
            }
        }

        const badRelCases = [
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${CORE_PROPERTIES_REL_TYPE}" Target="docProps/core.xml"/><Relationship Id="rId2" Type="${CORE_PROPERTIES_REL_TYPE}" Target="docProps/core2.xml"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${CORE_PROPERTIES_REL_TYPE}" Target="https://example.com/core.xml" TargetMode="External"/></Relationships>`,
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${CORE_PROPERTIES_REL_TYPE}" Target="docProps/missing.xml"/></Relationships>`,
        ];

        for (const rels of badRelCases) {
            try {
                makePkgWithCore(`<cp:coreProperties xmlns:cp="${CP_NS}"/>`, rels).coreProperties();
                expect.unreachable(`expected INVALID_CORE_PROPERTIES for ${rels}`);
            } catch (err) {
                expect(err).toBeInstanceOf(OpcError);
                expect((err as OpcError).code).toBe('INVALID_CORE_PROPERTIES');
            }
        }
    });
});
