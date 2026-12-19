import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
    PRESENTATION_STRICT_NS,
} from '../../../src/common/namespace.js';
import { PptxError } from '../../../src/errors.js';
import { FPresentation, openPresentation } from '../../../src/facade/presentation/index.js';

function makeSyntheticPptx(opts: {
    presPath?: string;
    relNs?: string;
    presXml: string;
    includeCoreProps?: boolean;
    externalRel?: boolean;
    omitPresPart?: boolean;
    omitOfficeDocRel?: boolean;
}): Uint8Array {
    const presPath = opts.presPath ?? 'ppt/presentation.xml';
    const relNs = opts.relNs ?? OFFICE_REL_NS;
    const relEntries: string[] = [];
    if (!opts.omitOfficeDocRel) {
        relEntries.push(
            `<Relationship Id="rId1" Type="${relNs}/officeDocument" Target="${opts.externalRel ? 'https://example.com/a.pptx' : presPath}"${opts.externalRel ? ' TargetMode="External"' : ''}/>`,
        );
    }
    if (opts.includeCoreProps) {
        relEntries.push(
            `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>`,
        );
    }

    const files: Record<string, Uint8Array> = {
        '[Content_Types].xml': strToU8(
            `<?xml version="1.0" encoding="UTF-8"?>` +
                `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
                `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
                `<Default Extension="xml" ContentType="application/xml"/>` +
                '</Types>',
        ),
        '_rels/.rels': strToU8(
            `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relEntries.join('')}</Relationships>`,
        ),
    };

    if (!opts.omitPresPart) {
        files[presPath] = strToU8(opts.presXml);
    }
    if (opts.includeCoreProps) {
        files['docProps/core.xml'] = strToU8(
            `<?xml version="1.0" encoding="UTF-8"?>` +
                `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">` +
                '<dc:title>Synthetic Deck</dc:title>' +
                '<dc:creator>fixture</dc:creator>' +
                '</cp:coreProperties>',
        );
    }

    return zipSync(files);
}

describe('FPresentation / openPresentation', () => {
    it('opens a presentation from non-standard officeDocument path and applies default firstSlideNum', () => {
        const bytes = makeSyntheticPptx({
            presPath: 'ppt/custom-deck.xml',
            includeCoreProps: true,
            presXml: `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:sldIdLst><p:sldId id="300" r:id="rId2"/><p:sldId id="256" r:id="rId3"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
        });

        const pres = openPresentation(bytes);
        expect(pres).toBeInstanceOf(FPresentation);
        expect(pres.rawPart.path).toBe('/ppt/custom-deck.xml');
        expect(pres.firstSlideNum).toBe(1);
        expect(pres.parts.presentation.firstSlideNum).toBeUndefined();
        expect(pres.slideSize).toEqual({ cx: 12192000, cy: 6858000, type: undefined });
        expect(pres.notesSize).toEqual({ cx: 6858000, cy: 9144000 });
        expect(pres.slideCount).toBe(2);
        expect(pres.slideEntries).toEqual([
            { index: 0, id: 300, rId: 'rId2' },
            { index: 1, id: 256, rId: 'rId3' },
        ]);
        expect(pres.parts.coreProperties()?.title).toBe('Synthetic Deck');
        expect(pres.parts.presentation.diagnostics).toEqual([]);
        // Unvisited slides (missing rId2/rId3 targets) must not be triggered by pres.diagnostics()
        expect(pres.diagnostics()).toEqual([]);
        expect(pres.xmlDocument()).toBe(pres.parts.presentation.xmlDocument());
    });

    it('opens a Strict OOXML presentation', () => {
        const bytes = makeSyntheticPptx({
            relNs: OFFICE_REL_STRICT_NS,
            presXml: `<p:presentation xmlns:p="${PRESENTATION_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}" firstSlideNum="5" conformance="strict"><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
        });
        const pres = FPresentation.open(bytes);
        expect(pres.firstSlideNum).toBe(5);
        expect(pres.slideCount).toBe(0);
        expect(pres.parts.presentation.conformance).toBe('strict');
    });

    it('throws MISSING_PRESENTATION when officeDocument relationship or target part is invalid', () => {
        const baseXml = `<p:presentation xmlns:p="${PRESENTATION_NS}"><p:notesSz cx="1" cy="1"/></p:presentation>`;
        const cases = [
            makeSyntheticPptx({ presXml: baseXml, omitOfficeDocRel: true }),
            makeSyntheticPptx({ presXml: baseXml, externalRel: true }),
            makeSyntheticPptx({ presXml: baseXml, omitPresPart: true }),
        ];

        for (const bytes of cases) {
            try {
                openPresentation(bytes);
                expect.fail('Expected MISSING_PRESENTATION');
            } catch (err) {
                expect(err).toBeInstanceOf(PptxError);
                expect((err as PptxError).code).toBe('MISSING_PRESENTATION');
            }
        }
    });
});
