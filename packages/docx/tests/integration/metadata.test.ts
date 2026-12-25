import { XmlDocument, XmlError } from '@ooxml-inspector/xml';
import { strToU8 } from 'fflate';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { openDocument } from '../../src/index.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

const guid = '{12345678-1234-4ABC-8DEF-1234567890AB}';
const rel = (id: string, type: string, path: string) =>
    `<Relationship Id="${id}" Type="${type}" Target="${path}" ${path.startsWith('https:') ? 'TargetMode="External"' : ''}/>`;
const rels = (xml: string) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${xml}</Relationships>`;
const error = (code: string, path: string) =>
    expect.objectContaining({ name: 'DocxError', code, path });
afterEach(() => vi.restoreAllMocks());

it.each(['footnotes', 'customXml'] as const)(
    '脚注和自定义 XML 共用目标时，先调用 %s 仍保留脚注诊断',
    (first) => {
        const r = office.slice(0, -'/officeDocument'.length);
        const links =
            rel('notes', `${r}/footnotes`, 'footnotes.xml') +
            rel('item', `${r}/customXml`, 'footnotes.xml');
        const doc = openDocument(
            makePackage({
                entries: {
                    'word/_rels/document.xml.rels': strToU8(rels(links)),
                    'word/footnotes.xml': strToU8(
                        `<w:footnotes xmlns:w="${word}"><w:footnote w:id="1"><w:ins/></w:footnote></w:footnotes>`,
                    ),
                },
            }),
        );
        doc.parts[first]();
        const notes = doc.parts.footnotes();
        const [item] = doc.parts.customXml();
        expect(item?.rawPart).toBe(notes?.rawPart);
        expect(item?.diagnostics).toEqual([]);
        expect(notes?.diagnostics).toMatchObject([
            { code: 'MISSING_REQUIRED_ATTRIBUTE', path: '/word/footnotes.xml', element: 'ins' },
        ]);
        expect(doc.diagnostics()).toEqual(notes?.diagnostics);
    },
);

describe.each([false, true])('按需读取元数据，Strict 为 %s', (strict) => {
    const ns = strict ? strictWord : word;
    const base = strict
        ? 'http://purl.oclc.org/ooxml/officeDocument'
        : 'http://schemas.openxmlformats.org/officeDocument/2006';
    const r = `${base}/relationships`;
    const app = strict ? 'extendedProperties' : 'extended-properties';
    const custom = strict ? 'customProperties' : 'custom-properties';
    const vt = `xmlns:v="${base}/docPropsVTypes"`;
    const props = `<d:datastoreItem xmlns:d="${base}/customXml" d:itemID="${guid}"><d:schemaRefs><d:schemaRef d:uri="urn:test"/></d:schemaRefs></d:datastoreItem>`;
    function open(root = '', main = '', files: Record<string, string> = {}) {
        return openDocument(
            makePackage({
                xml: documentXml(
                    `<w:body><w:sdt><w:sdtPr><w:dataBinding w:xpath="/x" w:storeItemID="${guid}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Cache</w:t></w:r></w:p></w:sdtContent></w:sdt></w:body>`,
                    '',
                    ns,
                ),
                relationships:
                    rel('main', strict ? strictOffice : office, 'word/document.xml') + root,
                entries: {
                    'word/_rels/document.xml.rels': strToU8(rels(main)),
                    ...Object.fromEntries(
                        Object.entries(files).map(([path, xml]) => [path, strToU8(xml)]),
                    ),
                },
            }),
        );
    }

    const files = {
        'data/f.xml': `<w:fonts xmlns:w="${ns}" xmlns:r="${r}"><w:font w:name="X"><w:charset w:characterSet="GBK"/><w:embedRegular r:id="font"/></w:font></w:fonts>`,
        'data/a.xml': `<Properties xmlns="${base}/${app}" ${vt}><Application>Word</Application><Words>7</Words><TitlesOfParts><v:vector baseType="lpstr" size="1"><v:lpstr>A</v:lpstr></v:vector></TitlesOfParts></Properties>`,
        'data/c.xml': `<Properties xmlns="${base}/${custom}" ${vt}><property fmtid="${guid}" pid="2" name="P" linkTarget="B"><v:lpwstr>Sample</v:lpwstr></property><property fmtid="${guid}" pid="3"><v:bool>1</v:bool></property></Properties>`,
    };

    it('忽略错误来源与孤立文件，缓存缺失关系', () => {
        const doc = open(
            rel('f', `${r}/fontTable`, 'data/f.xml') + rel('x', `${r}/customXml`, 'x.xml'),
            rel('a', `${r}/${app}`, '../data/a.xml') + rel('c', `${r}/${custom}`, '../data/c.xml'),
            files,
        );
        const source = vi.spyOn(doc.rawPart, 'relationships');
        const root = vi.spyOn(doc.rawPackage, 'relationships');
        for (let i = 0; i < 2; i++) {
            expect(doc.parts.fontTable()).toBeUndefined();
            expect(doc.parts.customXml()).toEqual([]);
            expect(doc.parts.appProperties()).toBeUndefined();
            expect(doc.parts.customProperties()).toBeUndefined();
        }
        expect(source).toHaveBeenCalledTimes(2);
        expect(root).toHaveBeenCalledTimes(2);
    });

    it('沿正确的关系类型读取自定义路径，保留属性分支和未解引用的字体', () => {
        const doc = open(
            rel('a', `${r}/${app}`, 'data/a.xml') + rel('c', `${r}/${custom}`, 'data/c.xml'),
            rel('f', `${r}/fontTable`, '../data/f.xml'),
            files,
        );
        expect(doc.parts.fontTable()?.fonts).toMatchObject([
            {
                name: 'X',
                charset: { characterSet: 'GBK', val: undefined },
                embedRegular: { rId: 'font' },
            },
        ]);
        expect(doc.parts.appProperties()).toMatchObject({
            Application: 'Word',
            Words: 7,
            TitlesOfParts: { items: [{ type: 'lpstr', value: 'A' }] },
        });
        expect(doc.parts.customProperties()?.properties).toMatchObject([
            {
                name: 'P',
                pid: 2,
                fmtid: guid,
                linkTarget: 'B',
                value: { type: 'lpwstr', value: 'Sample' },
            },
            { pid: 3, value: { type: 'bool', value: true } },
        ]);
    });

    it.each([
        ['fontTable', 'fontTable', 'INVALID_FONT_TABLE', 'data/f.xml'],
        ['appProperties', app, 'INVALID_APP_PROPERTIES', 'data/a.xml'],
        ['customProperties', custom, 'INVALID_CUSTOM_PROPERTIES', 'data/c.xml'],
    ] as const)(
        '%s 校验单值关系、失败可重试、成功后才缓存且按需建树',
        (key, suffix, code, path) => {
            const main = key === 'fontTable';
            const source = main ? '/word/document.xml' : '/_rels/.rels';
            const type = `${r}/${suffix}`;
            const link = rel('a', type, main ? `../${path}` : path);
            const load = (links: string, targets: Record<string, string> = {}) =>
                main ? open('', links, targets) : open(links, '', targets);
            expect(() => load(link).parts[key]()).toThrowError(error(code, `/${path}`));
            expect(() => load(link + rel('b', type, path), files).parts[key]()).toThrowError(
                error(code, source),
            );
            expect(() => load(rel('a', type, 'https://example.org')).parts[key]()).toThrowError(
                error(code, source),
            );
            const doc = load(link, files);
            const target = doc.rawPackage.part(path);
            if (!target) throw new Error('无测试目标');
            const bytes = vi
                .spyOn(target, 'bytes')
                .mockReturnValueOnce(strToU8('<wrong/>'))
                .mockReturnValueOnce(strToU8(files[path].slice(0, -1)));
            const tree = vi.spyOn(XmlDocument, 'parseBytes');
            expect(doc.diagnostics()).toEqual([]);
            expect(bytes).not.toHaveBeenCalled();
            expect(() => doc.parts[key]()).toThrowError(error(code, `/${path}`));
            expect(() => doc.parts[key]()).toThrowError(XmlError);
            const model = doc.parts[key]();
            expect(model?.rawPart).toBe(target);
            expect(model?.diagnostics).toEqual([]);
            expect(doc.parts[key]()).toBe(model);
            expect(bytes).toHaveBeenCalledTimes(3);
            expect(tree).not.toHaveBeenCalled();
            expect(model?.xmlDocument()).toBe(model?.xmlDocument());
            expect(tree).toHaveBeenCalledTimes(1);
        },
    );

    const itemType = `${r}/customXml`;
    const propType = `${r}/customXmlProps`;
    const items =
        rel('z', itemType, '../data/z.xml') +
        rel('a', itemType, '../data/a.xml') +
        rel('repeat', itemType, '../data/z.xml');
    const data = {
        'data/z.xml': '<x>Store</x>',
        'data/a.xml': '<other xmlns="urn:test"/>',
        'data/_rels/a.xml.rels': rels(rel('p', propType, 'info.xml')),
        'data/info.xml': props,
    };
    it('数据项按关系顺序加载，属性错误不缓存列表，重试沿用已成功的数据项', () => {
        const doc = open('', items, data);
        const first = doc.rawPackage.part('data/z.xml');
        const info = doc.rawPackage.part('data/info.xml');
        if (!first || !info) throw new Error('缺少数据项或属性');
        const bytes = vi.spyOn(first, 'bytes');
        const retry = vi.spyOn(info, 'bytes').mockReturnValueOnce(strToU8('<bad/>'));
        const tree = vi.spyOn(XmlDocument, 'parseBytes');
        expect(doc.parts.document.body?.blocks[0]).toMatchObject({
            sdtContent: [{ paragraph: { content: [{ run: { content: [{ text: 'Cache' }] } }] } }],
        });
        expect(doc.diagnostics()).toEqual([]);
        expect(bytes).not.toHaveBeenCalled();
        expect(() => doc.parts.customXml()).toThrowError(
            error('INVALID_CUSTOM_XML', '/data/info.xml'),
        );
        const result = doc.parts.customXml();
        expect(doc.parts.customXml()).toBe(result);
        expect(result.map((p) => p.path)).toEqual(['/data/z.xml', '/data/a.xml', '/data/z.xml']);
        expect(result[0]).toBe(result[2]);
        expect(result[0]?.properties).toBeUndefined();
        expect(result[0]?.rawPart).toBe(first);
        expect(bytes).toHaveBeenCalledTimes(1);
        expect(retry).toHaveBeenCalledTimes(2);
        const properties = result[1]?.properties;
        expect(properties).toMatchObject({
            itemId: guid,
            schemaRefs: ['urn:test'],
            diagnostics: [],
        });
        expect(properties?.rawPart).toBe(info);
        expect(tree).not.toHaveBeenCalled();
        expect(result[0]?.xmlDocument().root.rawStr()).toBe('<x>Store</x>');
        expect(result[0]?.xmlDocument()).toBe(result[2]?.xmlDocument());
        expect(properties?.xmlDocument().root.name).toBe('datastoreItem');
        expect(properties?.xmlDocument()).toBe(properties?.xmlDocument());
        expect(tree).toHaveBeenCalledTimes(2);
    });
    it('拒绝外部、悬空、重复的属性关系和损坏的数据项 XML', () => {
        const invalid = (path: string) => error('INVALID_CUSTOM_XML', path);
        expect(() =>
            open('', rel('x', itemType, 'https://example.org')).parts.customXml(),
        ).toThrowError(invalid('/word/document.xml'));
        expect(() => open('', items).parts.customXml()).toThrowError(invalid('/data/z.xml'));
        const load = (links: string) =>
            open('', items, { ...data, 'data/_rels/a.xml.rels': rels(links) }).parts.customXml();
        expect(() => load(rel('a', propType, 'https://example.org'))).toThrowError(
            invalid('/data/a.xml'),
        );
        expect(() => load(rel('a', propType, 'b.xml'))).toThrowError(invalid('/data/b.xml'));
        expect(() =>
            load(rel('a', propType, 'info.xml') + rel('b', propType, 'info.xml')),
        ).toThrowError(invalid('/data/a.xml'));
        expect(() =>
            open('', items, { ...data, 'data/z.xml': '<a><b></a>' }).parts.customXml(),
        ).toThrowError(XmlError);
    });
});
