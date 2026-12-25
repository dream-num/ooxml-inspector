import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OpcError, Package, Part, openPackage } from '../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_DOC_REL =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const WORKSHEET_REL =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const DRAWING_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const HYPERLINK_REL =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

describe('Package & Part', () => {
    it('opens an OPC archive with layered view and traverses multi-hop relationships', () => {
        const fakePng = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
        const archive = zipSync({
            '[Content_Types].xml': strToU8(`<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
                <Default Extension="png" ContentType="image/png"/>
                <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            </Types>`),
            '_rels/.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_DOC_REL}" Target="xl/workbook.xml"/>
            </Relationships>`),
            'xl/workbook.xml': new Uint8Array([0xef, 0xbb, 0xbf, ...strToU8('<workbook/>')]),
            'xl/_rels/workbook.xml.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${WORKSHEET_REL}" Target="worksheets/sheet1.xml"/>
            </Relationships>`),
            'xl/worksheets/sheet1.xml': strToU8('<worksheet/>'),
            'xl/worksheets/_rels/sheet1.xml.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${DRAWING_REL}" Target="../drawings/drawing1.xml"/>
                <Relationship Id="rId2" Type="${HYPERLINK_REL}" Target="https://example.com" TargetMode="External"/>
            </Relationships>`),
            'xl/drawings/drawing1.xml': strToU8('<wsDr/>'),
            'xl/drawings/_rels/drawing1.xml.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${IMAGE_REL}" Target="../media/image1.png"/>
            </Relationships>`),
            'xl/media/image1.png': fakePng,
        });

        const pkg = openPackage(archive);
        expect(pkg).toBeInstanceOf(Package);

        // 分层视图：entries() 包含全部 9 个原始条目，parts() 只含 4 个业务 Part
        expect(pkg.entries()).toHaveLength(9);
        expect(pkg.parts().map((p) => p.path)).toEqual([
            '/xl/workbook.xml',
            '/xl/worksheets/sheet1.xml',
            '/xl/drawings/drawing1.xml',
            '/xl/media/image1.png',
        ]);
        expect(pkg.entry('/_rels/.rels')).toBeDefined();
        expect(pkg.part('/_rels/.rels')).toBeUndefined();
        expect(pkg.part('/[Content_Types].xml')).toBeUndefined();

        // 路径查找兼容带/不带前导 '/' 与 ASCII 大小写不敏感
        const workbook = pkg.part('xl/WORKBOOK.XML');
        expect(workbook).toBeInstanceOf(Part);
        expect(workbook?.path).toBe('/xl/workbook.xml');
        expect(workbook?.rawEntryName).toBe('xl/workbook.xml');
        expect(workbook?.contentType).toBe(
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
        );
        // UTF-8 BOM 自动剥离
        expect(workbook?.text()).toBe('<workbook/>');

        // 沿关系链跳转：pkg -> workbook -> sheet1 -> drawing1 -> image1.png
        const resolvedWorkbook = pkg.resolveRel('rId1');
        expect(resolvedWorkbook).toBe(workbook);
        expect(pkg.relatedParts(OFFICE_DOC_REL)).toEqual([workbook]);

        const sheet1 = resolvedWorkbook?.resolveRel('rId1');
        expect(sheet1?.path).toBe('/xl/worksheets/sheet1.xml');
        expect(sheet1?.contentType).toBe(
            'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
        );

        // 外链关系可读元信息，resolveRelTarget / resolveRel 返回 undefined
        const extRel = sheet1?.relationship('rId2');
        expect(extRel?.targetMode).toBe('External');
        expect(extRel?.target).toBe('https://example.com');
        expect(sheet1?.resolveRelTarget('rId2')).toBeUndefined();
        expect(sheet1?.resolveRel('rId2')).toBeUndefined();

        // Part 与 Package 的 Relationships Part 均支持按需 xmlDocument()
        expect(pkg.relationshipsPart()?.path).toBe('/_rels/.rels');
        expect(pkg.relationshipsPart()?.xmlDocument().root.name).toBe('Relationships');
        expect(pkg.relationshipsParts().map((r) => r.path)).toEqual([
            '/_rels/.rels',
            '/xl/_rels/workbook.xml.rels',
            '/xl/worksheets/_rels/sheet1.xml.rels',
            '/xl/drawings/_rels/drawing1.xml.rels',
        ]);
        expect(sheet1?.relationshipsPart()?.path).toBe('/xl/worksheets/_rels/sheet1.xml.rels');
        expect(sheet1?.relationshipsPart()?.xmlDocument().root.name).toBe('Relationships');

        const drawing1 = sheet1?.resolveRel('rId1');
        expect(drawing1?.contentType).toBe('application/xml');

        const image1 = drawing1?.resolveRel('rId1');
        expect(image1?.path).toBe('/xl/media/image1.png');
        expect(image1?.contentType).toBe('image/png');
        expect(image1?.bytes()).toEqual(fakePng);
    });

    it('按归档顺序聚合包根、业务 Part 与孤儿关系诊断，跳过的关系不参与导航', () => {
        const pkg = openPackage(
            zipSync({
                '[Content_Types].xml': strToU8(`<Types xmlns="${CT_NS}"/>`),
                '_rels/.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Type="${OFFICE_DOC_REL}" Target="xl/workbook.xml"/>
                <Relationship Id="main" Type="${OFFICE_DOC_REL}" Target="xl/workbook.xml"/>
            </Relationships>`),
                'xl/workbook.xml': strToU8('<workbook/>'),
                'xl/_rels/workbook.xml.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Id="sheet" Type="${WORKSHEET_REL}"/>
            </Relationships>`),
                'xl/_rels/orphan.xml.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Type="${IMAGE_REL}"/>
            </Relationships>`),
            }),
        );
        const book = pkg.resolveRel('main');
        expect(pkg.relatedParts()).toEqual([book]);
        expect(book?.relationships()).toEqual([]);
        expect(book?.resolveRelTarget('sheet')).toBeUndefined();
        expect(pkg.diagnostics().map((d) => [d.path, d.attribute])).toEqual([
            ['/_rels/.rels', 'Id'],
            ['/xl/_rels/workbook.xml.rels', 'Target'],
            ['/xl/_rels/orphan.xml.rels', 'Id'],
            ['/xl/_rels/orphan.xml.rels', 'Target'],
        ]);
        expect(pkg.diagnostics()).toEqual(pkg.relationshipsParts().flatMap((r) => r.diagnostics));
    });

    it('exposes dangling internal relationships without failing openPackage', () => {
        const archive = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            '_rels/.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_DOC_REL}" Target="xl/missing.xml"/>
            </Relationships>`),
        });

        const pkg = openPackage(archive);
        const rel = pkg.relationship('rId1');
        expect(rel).toEqual({
            id: 'rId1',
            type: OFFICE_DOC_REL,
            target: 'xl/missing.xml',
            targetMode: undefined,
        });
        expect(pkg.resolveRelTarget('rId1')).toBe('/xl/missing.xml');
        expect(pkg.resolveRel('rId1')).toBeUndefined();
        expect(pkg.relatedParts()).toEqual([]);
    });

    it('validates and exposes orphan .rels files and rejects escaping internal targets', () => {
        const orphanValid = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            'xl/_rels/orphan.xml.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${WORKSHEET_REL}" Target="worksheets/sheet1.xml"/>
            </Relationships>`),
        });
        const pkg = openPackage(orphanValid);
        expect(pkg.relationshipsPart('/xl/_rels/orphan.xml.rels')?.relationships).toHaveLength(1);
        expect(pkg.relationshipsParts().map((r) => r.path)).toEqual(['/xl/_rels/orphan.xml.rels']);

        const orphanMalformed = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            'xl/_rels/orphan.xml.rels': strToU8('<Relationships><broken>'),
        });
        try {
            openPackage(orphanMalformed);
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('INVALID_RELS');
        }

        const escapingTarget = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            'xl/workbook.xml': strToU8('<workbook/>'),
            'xl/_rels/workbook.xml.rels': strToU8(`<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${WORKSHEET_REL}" Target="../../escape.xml"/>
            </Relationships>`),
        });
        try {
            openPackage(escapingTarget);
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('INVALID_RELS');
        }
    });

    it('opens a minimal package with no .rels files at all', () => {
        const archive = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="txt" ContentType="text/plain"/></Types>`,
            ),
            'hello.txt': strToU8('hi'),
        });

        const pkg = openPackage(archive);
        expect(pkg.diagnostics()).toEqual([]);
        expect(pkg.relationships()).toEqual([]);
        expect(pkg.part('/hello.txt')?.text()).toBe('hi');
        expect(pkg.part('/hello.txt')?.relationships()).toEqual([]);
    });

    it('throws typed OpcError on missing ContentTypes, invalid rels, bad UTF-8 text, and size limit', () => {
        const noCt = zipSync({ 'a.txt': strToU8('hi') });
        try {
            openPackage(noCt);
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('MISSING_CONTENT_TYPES');
        }

        const badPartRels = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            'xl/workbook.xml': strToU8('<workbook/>'),
            'xl/_rels/workbook.xml.rels': strToU8('<Relationships><broken>'),
        });
        try {
            openPackage(badPartRels);
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('INVALID_RELS');
        }

        const binaryPartPkg = openPackage(
            zipSync({
                '[Content_Types].xml': strToU8(
                    `<Types xmlns="${CT_NS}"><Default Extension="bin" ContentType="application/octet-stream"/></Types>`,
                ),
                'raw.bin': new Uint8Array([0xff, 0xfe, 0x00]),
            }),
        );
        try {
            binaryPartPkg.part('/raw.bin')?.text();
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('INVALID_UTF8');
        }

        try {
            openPackage(noCt, { maxUncompressedBytes: 1 });
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('SIZE_LIMIT_EXCEEDED');
        }
    });
});
