import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';

import type { PartDiagnostic } from '../../../src/index.js';

const PRES_DIAG: PartDiagnostic = {
    code: 'INVALID_VALUE',
    element: 'sldSz',
    attribute: 'type',
    path: '/ppt/presentation.xml',
    message: 'Synthetic presentation diagnostic',
    rawValue: 'wide',
};

const SLIDE1_DIAG: PartDiagnostic = {
    code: 'OUT_OF_ORDER_ELEMENT',
    path: '/ppt/slides/slide1.xml',
    message: 'Synthetic slide1 diagnostic',
};

const SLIDE2_DIAG: PartDiagnostic = {
    code: 'CONFLICTING_ELEMENTS',
    path: '/ppt/slides/slide2.xml',
    message: 'Synthetic slide2 diagnostic',
};

vi.mock('../../../src/parts/presentation/index.js', async (importOriginal) => {
    const actual =
        await importOriginal<typeof import('../../../src/parts/presentation/index.js')>();
    return {
        ...actual,
        parsePresentationPart: (part: Parameters<typeof actual.parsePresentationPart>[0]) => ({
            ...actual.parsePresentationPart(part),
            diagnostics: [PRES_DIAG],
        }),
    };
});

vi.mock('../../../src/parts/slide/index.js', async (importOriginal) => {
    const actual = await importOriginal<typeof import('../../../src/parts/slide/index.js')>();
    return {
        ...actual,
        parseSlidePartWithVariant: (
            part: Parameters<typeof actual.parseSlidePartWithVariant>[0],
        ) => {
            const parsed = actual.parseSlidePartWithVariant(part);
            const diagnostics =
                part.path === '/ppt/slides/slide1.xml'
                    ? [SLIDE1_DIAG]
                    : part.path === '/ppt/slides/slide2.xml'
                      ? [SLIDE2_DIAG]
                      : [];
            return {
                ...parsed,
                slide: {
                    ...parsed.slide,
                    diagnostics,
                },
            };
        },
    };
});

import { openPresentation } from '../../../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PRESENTATION_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const DRAWINGML_MAIN_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

function makePresentationBytes(): Uint8Array {
    const slideXml = `<p:sld xmlns:p="${PRESENTATION_NS}" xmlns:a="${DRAWINGML_MAIN_NS}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sld>`;
    return zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
        ),
        '_rels/.rels': strToU8(
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
        ),
        'ppt/presentation.xml': strToU8(
            `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}">
                <p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>
                <p:notesSz cx="6858000" cy="9144000"/>
            </p:presentation>`,
        ),
        'ppt/_rels/presentation.xml.rels': strToU8(
            `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/slide" Target="slides/slide1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/slide" Target="slides/slide2.xml"/>
            </Relationships>`,
        ),
        'ppt/slides/slide1.xml': strToU8(slideXml),
        'ppt/slides/slide2.xml': strToU8(slideXml),
    });
}

describe('FPresentation.diagnostics() end-to-end aggregation', () => {
    it('aggregates non-empty diagnostics from root and lazily loaded variant-wrapped slides without duplicates', () => {
        const pres = openPresentation(makePresentationBytes());

        // Only root presentation.xml is loaded on open
        expect(pres.parts.presentation.diagnostics).toEqual([PRES_DIAG]);
        expect(pres.diagnostics()).toEqual([PRES_DIAG]);

        // Load slide 0 lazily; slide 1 remains unvisited
        const slide0 = pres.slideAt(0);
        expect(slide0?.parts.slide.diagnostics).toEqual([SLIDE1_DIAG]);
        expect(pres.diagnostics()).toEqual([PRES_DIAG, SLIDE1_DIAG]);

        // Re-accessing cached slide 0 must not duplicate diagnostics
        expect(pres.slideAt(0)?.parts.slide).toBe(slide0?.parts.slide);
        expect(pres.diagnostics()).toEqual([PRES_DIAG, SLIDE1_DIAG]);

        // Load slide 1 lazily
        const slide1 = pres.slideAt(1);
        expect(slide1?.parts.slide.diagnostics).toEqual([SLIDE2_DIAG]);
        expect(pres.diagnostics()).toEqual([PRES_DIAG, SLIDE1_DIAG, SLIDE2_DIAG]);
    });
});
