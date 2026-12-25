import { OpcError } from '@ooxml-inspector/opc';
import { XmlDocument, XmlError } from '@ooxml-inspector/xml';
import { describe, expect, it, vi } from 'vitest';
import { DocxError, FDocument, openDocument } from '../../src/index.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

describe('打开 DOCX', () => {
    it.each([
        [word, office, 'transitional', 'word/document.xml'],
        [strictWord, strictOffice, 'strict', 'custom/main.xml'],
    ] as const)('按包根关系定位 %s', (ns, type, conformance, path) => {
        const bytes = makePackage({
            path,
            relationships: `<Relationship Id="other" Type="urn:other" Target="unused.xml"/>
            <Relationship Id="doc" Type="${type}" Target="${path}"/>`,
            xml: documentXml(
                '<w:body><w:p/><w:sectPr/></w:body>',
                `w:conformance="${conformance}"`,
                ns,
            ),
        });
        for (const open of [openDocument, FDocument.open]) {
            const doc = open(bytes);
            expect(doc).toBeInstanceOf(FDocument);
            expect(doc.rawPart).toBe(doc.rawPackage.part(`/${path}`));
            expect(doc.parts.document.rawPart).toBe(doc.rawPart);
            expect(doc.parts.document.path).toBe(`/${path}`);
            expect(doc.parts.document.body).toStrictEqual({
                sectPr: expect.objectContaining({ headerReferences: [], footerReferences: [] }),
                blocks: [{ type: 'paragraph', paragraph: { pPr: undefined, content: [] } }],
            });
            expect(doc.parts.document.conformance).toBe(conformance);
            expect(doc.parts.coreProperties()).toBeUndefined();
            expect(doc.diagnostics()).toEqual([]);
        }
    });

    it.each([
        '',
        '<Relationship Id="doc" Type="urn:unknown/officeDocument" Target="word/document.xml"/>',
        `<Relationship Id="doc" Type="${office}" TargetMode="External" Target="https://example.org/doc.xml"/>`,
        `<Relationship Id="doc1" Type="${office}" TargetMode="External" Target="https://example.org/doc.xml"/>
        <Relationship Id="doc2" Type="${office}" Target="word/document.xml"/>`,
        `<Relationship Id="doc" Type="${strictOffice}" Target="missing.xml"/>`,
        `<Relationship Id="doc1" Type="${office}" Target="missing.xml"/>
        <Relationship Id="doc2" Type="${office}" Target="word/document.xml"/>`,
    ])('缺失、外部或悬空的主文档关系 %s', (relationships) => {
        const bytes = makePackage({ relationships });
        expect(() => openDocument(bytes)).toThrowError(
            expect.objectContaining({
                name: 'DocxError',
                code: 'MISSING_DOCUMENT',
                path: relationships.includes('missing.xml') ? '/missing.xml' : undefined,
            }),
        );
    });

    it('背景色非法空白字面量触发 INVALID_DOCUMENT', () => {
        const bytes = makePackage({
            xml: documentXml('<w:background w:color=" auto "/><w:body/>'),
        });
        expect(() => openDocument(bytes)).toThrowError(
            expect.objectContaining({
                name: 'DocxError',
                code: 'INVALID_DOCUMENT',
                path: '/word/document.xml',
            }),
        );
    });

    it('通过 OPC 缓存核心属性', () => {
        const doc = openDocument(
            makePackage({
                core: `<cp:coreProperties
            xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
            xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>标题</dc:title></cp:coreProperties>`,
            }),
        );
        const props = doc.parts.coreProperties();
        expect(props?.title).toBe('标题');
        expect(doc.parts.coreProperties()).toBe(props);
        expect(props).toBe(doc.rawPackage.coreProperties());
    });

    it('诊断聚合不会触发核心属性加载，错误按需透出', () => {
        const doc = openDocument(makePackage({ core: '<wrong/>' }));
        expect(doc.diagnostics()).toEqual([]);
        expect(() => doc.parts.coreProperties()).toThrowError(OpcError);
        expect(() => doc.parts.coreProperties()).toThrowError(
            expect.objectContaining({ code: 'INVALID_CORE_PROPERTIES' }),
        );
    });

    it('按需从快照构建 XML Tree，解析失败后重试，成功后两个入口共享实例', () => {
        const spy = vi.spyOn(XmlDocument, 'parseBytes');
        try {
            const xml = documentXml('<w:body><w:p><w:r><w:t>A</w:t></w:r></w:p></w:body>');
            const doc = openDocument(makePackage({ xml }));
            doc.rawPart.bytes().fill(0);
            expect(doc.diagnostics()).toEqual([]);
            expect(spy).not.toHaveBeenCalled();
            spy.mockImplementationOnce(() => {
                throw new Error('模拟失败');
            });
            expect(() => doc.xmlDocument()).toThrow('模拟失败');
            const tree = doc.parts.document.xmlDocument();
            expect(tree.root.rawStr()).toBe(xml);
            expect(doc.xmlDocument()).toBe(tree);
            expect(doc.xmlDocument()).toBe(tree);
            expect(spy).toHaveBeenCalledTimes(2);
        } finally {
            spy.mockRestore();
        }
    });

    it('区分领域、XML 与 OPC 错误并透传解压限制', () => {
        expect(() => openDocument(makePackage({ xml: '<wrong/>' }))).toThrowError(DocxError);
        expect(() => openDocument(makePackage({ xml: documentXml('<w:body>') }))).toThrowError(
            XmlError,
        );
        expect(() => openDocument(new Uint8Array())).toThrowError(OpcError);
        for (const open of [openDocument, FDocument.open]) {
            expect(() => open(makePackage(), { maxUncompressedBytes: 1 })).toThrowError(
                expect.objectContaining({ name: 'OpcError', code: 'SIZE_LIMIT_EXCEEDED' }),
            );
        }
    });
});
