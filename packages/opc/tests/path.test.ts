import { describe, expect, it } from 'vitest';

import { OpcError } from '../src/errors.js';
import {
    CONTENT_TYPES_PATH,
    PACKAGE_RELS_PATH,
    getPartExtension,
    isContentTypesPath,
    isDirectoryEntryName,
    isRelsPath,
    normalizeOpcPath,
    normalizeZipEntryPath,
    relsPathForPart,
    resolveRelationshipTarget,
    toLookupKey,
} from '../src/path.js';

describe('path utilities', () => {
    it('normalizes valid ZIP entry paths and rejects traversal or malformed segments', () => {
        expect(normalizeZipEntryPath('xl/worksheets/sheet1.xml')).toBe('/xl/worksheets/sheet1.xml');
        expect(normalizeZipEntryPath('/xl/workbook.xml')).toBe('/xl/workbook.xml');
        expect(normalizeZipEntryPath('xl\\worksheets\\sheet1.xml')).toBe(
            '/xl/worksheets/sheet1.xml',
        );
        expect(normalizeZipEntryPath('./xl/workbook.xml')).toBe('/xl/workbook.xml');

        for (const bad of [
            '',
            '/',
            'xl/',
            'xl//workbook.xml',
            '../evil.xml',
            'xl/../evil.xml',
            'a\0b',
        ]) {
            expect(() => normalizeZipEntryPath(bad)).toThrowError(OpcError);
            try {
                normalizeZipEntryPath(bad);
            } catch (err) {
                expect((err as OpcError).code).toBe('INVALID_ZIP_PATH');
            }
        }
    });

    it('detects ZIP directory placeholder names', () => {
        expect(isDirectoryEntryName('xl/')).toBe(true);
        expect(isDirectoryEntryName('xl\\worksheets\\')).toBe(true);
        expect(isDirectoryEntryName('xl/workbook.xml')).toBe(false);
    });

    it('normalizes OPC query paths and compares ASCII case-insensitively', () => {
        expect(normalizeOpcPath('xl/sharedStrings.xml')).toBe('/xl/sharedStrings.xml');
        expect(normalizeOpcPath('/xl/worksheets/../styles.xml')).toBe('/xl/styles.xml');
        expect(normalizeOpcPath('../escape.xml')).toBeUndefined();
        expect(normalizeOpcPath('')).toBeUndefined();

        expect(toLookupKey('/xl/SharedStrings.XML')).toBe('/xl/sharedstrings.xml');
    });

    it('classifies [Content_Types].xml and .rels paths per ECMA-376 Part 2', () => {
        expect(isContentTypesPath(CONTENT_TYPES_PATH)).toBe(true);
        expect(isContentTypesPath('/[content_types].xml')).toBe(true);
        expect(isContentTypesPath('/xl/[Content_Types].xml')).toBe(false);

        expect(isRelsPath(PACKAGE_RELS_PATH)).toBe(true);
        expect(isRelsPath('/xl/_rels/workbook.xml.rels')).toBe(true);
        expect(isRelsPath('/xl/worksheets/_RELS/sheet1.xml.RELS')).toBe(true);
        expect(isRelsPath('/xl/workbook.xml')).toBe(false);
        expect(isRelsPath('/xl/fake.rels')).toBe(false);
    });

    it('derives .rels paths and resolves internal relationship targets', () => {
        expect(relsPathForPart('/xl/workbook.xml')).toBe('/xl/_rels/workbook.xml.rels');
        expect(relsPathForPart('/xl/worksheets/sheet1.xml')).toBe(
            '/xl/worksheets/_rels/sheet1.xml.rels',
        );
        expect(relsPathForPart('/rootPart.xml')).toBe('/_rels/rootPart.xml.rels');

        // Package root rels
        expect(resolveRelationshipTarget(null, 'xl/workbook.xml')).toBe('/xl/workbook.xml');
        expect(resolveRelationshipTarget(null, '/xl/workbook.xml')).toBe('/xl/workbook.xml');

        // Part-relative and absolute targets
        expect(resolveRelationshipTarget('/xl/workbook.xml', 'worksheets/sheet1.xml')).toBe(
            '/xl/worksheets/sheet1.xml',
        );
        expect(resolveRelationshipTarget('/xl/workbook.xml', '/xl/styles.xml')).toBe(
            '/xl/styles.xml',
        );
        expect(
            resolveRelationshipTarget('/xl/worksheets/sheet1.xml', '../drawings/drawing1.xml'),
        ).toBe('/xl/drawings/drawing1.xml');
        expect(resolveRelationshipTarget('/xl/drawings/drawing1.xml', '../media/image1.png')).toBe(
            '/xl/media/image1.png',
        );

        // Escaping above package root
        expect(resolveRelationshipTarget('/xl/workbook.xml', '../../outside.xml')).toBeUndefined();
        expect(resolveRelationshipTarget(null, '')).toBeUndefined();
    });

    it('extracts lowercase extensions including .rels dotfiles', () => {
        expect(getPartExtension('/xl/worksheets/sheet1.xml')).toBe('xml');
        expect(getPartExtension('/xl/media/PHOTO.PNG')).toBe('png');
        expect(getPartExtension('/_rels/.rels')).toBe('rels');
        expect(getPartExtension('/xl/embeddings/noext')).toBeUndefined();
        expect(getPartExtension('/xl/trailingdot.')).toBeUndefined();
    });
});
