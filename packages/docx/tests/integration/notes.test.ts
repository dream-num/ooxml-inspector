import { XmlDocument, XmlError } from '@ooxml-inspector/xml';
import { strToU8 } from 'fflate';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { openDocument } from '../../src/index.js';
import { inline, namespaces, picture, relNs, strictRelNs } from '../drawing.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

function rel(id: string, type: string, target: string) {
    const mode = target.startsWith('https:') ? 'TargetMode="External"' : '';
    return `<Relationship Id="${id}" Type="${type}" Target="${target}" ${mode}/>`;
}

function open(rels: string, files: Record<string, string> = {}, body = '', strict = false) {
    return openDocument(
        makePackage({
            relationships: rel('main', strict ? strictOffice : office, 'word/document.xml'),
            xml: documentXml(`<w:body>${body}</w:body>`, '', strict ? strictWord : word),
            entries: {
                'word/_rels/document.xml.rels': strToU8(
                    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
                ),
                ...Object.fromEntries(
                    Object.entries(files).map(([path, xml]) => [path, strToU8(xml)]),
                ),
            },
        }),
    );
}

afterEach(() => vi.restoreAllMocks());

describe.each([
    ['footnotes', 'footnote', 'INVALID_FOOTNOTES'],
    ['endnotes', 'endnote', 'INVALID_ENDNOTES'],
] as const)('按需加载 %s', (kind, item, code) => {
    const path = 'data/notes.xml';
    const type = `${relNs}/${kind}`;
    const link = rel('notes', type, '../data/notes.xml');
    const files = { [path]: `<w:${kind} xmlns:w="${word}"/>` };
    const error = (file: string) =>
        expect.objectContaining({ name: 'DocxError', code, path: `/${file}` });

    it('没有关系时缓存缺失结果，保留悬空正文引用', () => {
        const doc = open('', files, `<w:p><w:r><w:${item}Reference w:id="99"/></w:r></w:p>`);
        const spy = vi.spyOn(doc.rawPart, 'relationships');
        expect(doc.parts[kind]()).toBeUndefined();
        expect(doc.parts[kind]()).toBeUndefined();
        expect(spy).toHaveBeenCalledTimes(1);
        expect(doc.paragraphs()[0]?.partModel.content).toMatchObject([
            { run: { content: [{ type: `${item}Reference`, id: '99' }] } },
        ]);
        expect(doc.diagnostics()).toEqual([]);
    });

    it('重复、外部和悬空关系仅在请求对应 Part 时失败', () => {
        const duplicate = open(link + rel('other', type, 'other.xml'), files);
        const external = open(rel('e', type, 'https://example.org/notes.xml'));
        const missing = open(link);
        expect(() => duplicate.parts[kind]()).toThrowError(error('word/document.xml'));
        expect(() => external.parts[kind]()).toThrowError(error('word/document.xml'));
        expect(() => missing.parts[kind]()).toThrowError(error(path));
    });

    it('根与 XML 解析失败后可重试，成功后缓存模型与按需 XML Tree', () => {
        const doc = open(link, files);
        const target = doc.rawPackage.part(path);
        if (!target) throw new Error('缺少测试 Part');
        const bytes = vi
            .spyOn(target, 'bytes')
            .mockReturnValueOnce(strToU8(`<${kind} xmlns="urn:wrong"/>`))
            .mockReturnValueOnce(strToU8(`<wrong xmlns="${word}"/>`))
            .mockReturnValueOnce(strToU8(`<${kind} xmlns="${word}">`));
        const tree = vi.spyOn(XmlDocument, 'parseBytes');
        expect(doc.diagnostics()).toEqual([]);
        expect(bytes).not.toHaveBeenCalled();
        expect(() => doc.parts[kind]()).toThrowError(error(path));
        expect(() => doc.parts[kind]()).toThrowError(error(path));
        expect(() => doc.parts[kind]()).toThrowError(XmlError);
        const part = doc.parts[kind]();
        if (!part) throw new Error('缺少注释 Part');
        expect(part.rawPart).toBe(target);
        expect(part.path).toBe('/data/notes.xml');
        expect(part.diagnostics).toEqual([]);
        expect(doc.parts[kind]()).toBe(part);
        expect(bytes).toHaveBeenCalledTimes(4);
        expect(tree).not.toHaveBeenCalled();
        expect(part.xmlDocument().root.name).toBe(kind);
        expect(part.xmlDocument()).toBe(part.xmlDocument());
        expect(tree).toHaveBeenCalledTimes(1);
    });

    it('注内绘图的诊断只在成功加载后聚合一次', () => {
        const payload = picture().replace(
            '</pic:spPr>',
            `<a:extLst><a:ext uri="{91240B29-F687-4F45-9708-019B960494DF}">
            <x:hiddenLine xmlns:x="http://schemas.microsoft.com/office/drawing/2010/main"><a:grpFill/></x:hiddenLine>
            </a:ext></a:extLst></pic:spPr>`,
        );
        const xml = `<w:${kind} xmlns:w="${word}" ${namespaces()}><w:${item} w:id="0">
            <w:p><w:r><w:drawing>${inline(payload)}</w:drawing></w:r></w:p></w:${item}></w:${kind}>`;
        const doc = open(link, { [path]: xml });
        const target = doc.rawPackage.part(path);
        if (!target) throw new Error('缺少测试 Part');
        vi.spyOn(target, 'bytes').mockReturnValueOnce(
            strToU8(xml.replace(`</w:${kind}>`, `<w:${item}/></w:${kind}>`)),
        );
        expect(() => doc.parts[kind]()).toThrowError(error(path));
        expect(doc.diagnostics()).toEqual([]);
        const part = doc.parts[kind]();
        expect(part?.diagnostics).toMatchObject([
            { code: 'UNEXPECTED_ELEMENT', path: '/data/notes.xml' },
        ]);
        expect(doc.parts[kind]()).toBe(part);
        expect(doc.diagnostics()).toEqual(part?.diagnostics);
        expect(doc.parts.embeddedPictures()).toEqual([]);
    });
});

describe('脚注尾注与主文档的声明边界', () => {
    it.each([false, true])(
        '按变体读取两份注项和设置，正文文本跳过六种标记，Strict=%s',
        (strict) => {
            const ns = strict ? strictWord : word;
            const base = strict ? strictRelNs : relNs;
            const other = strict ? relNs : strictRelNs;
            const noteXml = (item: string) => `<w:${item}s xmlns:w="${ns}">
            <w:${item} w:id="-1" w:type="separator"><w:p><w:r><w:separator/></w:r></w:p></w:${item}>
            <w:${item} w:id="0" w:type="continuationSeparator"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${item}>
            <w:${item} w:id="1" w:type="continuationNotice"><w:p><w:r><w:t>NEXT</w:t></w:r></w:p></w:${item}>
            <w:${item} w:id="7"><w:p><w:r><w:${item}Ref/><w:t>注</w:t></w:r></w:p>
            <w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p><w:r><w:t>T</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:${item}>
        </w:${item}s>`;
            const links = ['footnotes', 'endnotes', 'settings']
                .map(
                    (k) =>
                        rel(k, `${base}/${k}`, `../custom/${k}.xml`) +
                        rel(`${k}Other`, `${other}/${k}`, 'ignored.xml'),
                )
                .join('');
            const doc = open(
                links,
                {
                    'custom/footnotes.xml': noteXml('footnote'),
                    'custom/endnotes.xml': noteXml('endnote'),
                    'custom/settings.xml': `<w:settings xmlns:w="${ns}">
                <w:footnotePr><w:numFmt w:val="lowerLetter"/><w:footnote w:id="-1"/><w:footnote w:id="0"/><w:footnote w:id="1"/></w:footnotePr>
                <w:endnotePr><w:pos w:val="sectEnd"/><w:endnote w:id="0"/></w:endnotePr></w:settings>`,
                },
                `<w:p><w:pPr><w:sectPr><w:footnotePr><w:pos w:val="sectEnd"/></w:footnotePr></w:sectPr></w:pPr>
            <w:r><w:t>A</w:t><w:footnoteReference w:id="7" w:customMarkFollows="1"/><w:t>*</w:t>
            <w:endnoteReference w:id="7" w:customMarkFollows="0"/><w:footnoteRef/><w:endnoteRef/><w:separator/><w:continuationSeparator/><w:t>B</w:t></w:r></w:p>
            <w:sectPr><w:footnotePr><w:pos w:val="beneathText"/><w:numFmt w:val="upperRoman"/><w:numStart w:val="3"/><w:numRestart w:val="eachPage"/></w:footnotePr>
            <w:endnotePr><w:pos w:val="sectEnd"/><w:numFmt w:val="upperLetter"/><w:numStart w:val="5"/><w:numRestart w:val="eachSect"/></w:endnotePr></w:sectPr>`,
                strict,
            );
            const target = doc.rawPackage.part('custom/endnotes.xml');
            if (!target) throw new Error('缺少尾注 Part');
            const spy = vi.spyOn(target, 'bytes');
            const paragraph = doc.paragraphs()[0];
            expect(paragraph?.text()).toBe('A*B');
            expect(doc.text()).toBe('A*B');
            expect(paragraph?.partModel.content).toMatchObject([
                {
                    run: {
                        content: [
                            { text: 'A' },
                            { type: 'footnoteReference', id: '7', customMarkFollows: true },
                            { text: '*' },
                            { type: 'endnoteReference', id: '7', customMarkFollows: false },
                            { type: 'footnoteRef' },
                            { type: 'endnoteRef' },
                            { type: 'separator' },
                            { type: 'continuationSeparator' },
                            { text: 'B' },
                        ],
                    },
                },
            ]);
            expect(doc.sections()[0]?.partModel.footnotePr).toStrictEqual({ pos: 'sectEnd' });
            expect(doc.parts.document.body?.sectPr).toMatchObject({
                footnotePr: {
                    pos: 'beneathText',
                    numFmt: 'upperRoman',
                    numStart: 3,
                    numRestart: 'eachPage',
                },
                endnotePr: {
                    pos: 'sectEnd',
                    numFmt: 'upperLetter',
                    numStart: 5,
                    numRestart: 'eachSect',
                },
            });
            expect(doc.parts.settings()).toMatchObject({
                footnotePr: { numFmt: 'lowerLetter', footnotes: ['-1', '0', '1'] },
                endnotePr: { pos: 'sectEnd', endnotes: ['0'] },
            });
            const footnotes = doc.parts.footnotes()?.footnotes;
            expect(spy).not.toHaveBeenCalled();
            const endnotes = doc.parts.endnotes()?.endnotes;
            const block = (...content: object[]) => ({
                type: 'paragraph',
                paragraph: { content: [{ run: { content } }] },
            });
            for (const [notes, marker] of [
                [footnotes, 'footnoteRef'],
                [endnotes, 'endnoteRef'],
            ] as const) {
                expect(notes).toMatchObject([
                    { id: '-1', type: 'separator', blocks: [block({ type: 'separator' })] },
                    {
                        id: '0',
                        type: 'continuationSeparator',
                        blocks: [block({ type: 'continuationSeparator' })],
                    },
                    { id: '1', type: 'continuationNotice', blocks: [block({ text: 'NEXT' })] },
                    {
                        id: '7',
                        blocks: [
                            block({ type: marker }, { text: '注' }),
                            {
                                type: 'table',
                                table: { rows: [{ cells: [{ blocks: [block({ text: 'T' })] }] }] },
                            },
                            { type: 'paragraph' },
                        ],
                    },
                ]);
                expect(notes?.[3]?.type).toBeUndefined();
            }
            expect(doc.text()).toBe('A*B');
        },
    );

    it.each([
        '<w:p><w:r><w:footnoteReference/></w:r></w:p>',
        '<w:p><w:r><w:endnoteReference w:id="abc"/></w:r></w:p>',
        '<w:p><w:r><w:separator>线</w:separator></w:r></w:p>',
        '<w:p><w:r><w:continuationSeparator><w:t/></w:continuationSeparator></w:r></w:p>',
        '<w:sectPr><w:footnotePr><w:footnote w:id="-1"/></w:footnotePr></w:sectPr>',
    ])('正文非法声明使用主文档错误码 %s', (body) => {
        expect(() => open('', {}, body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DOCUMENT', path: '/word/document.xml' }),
        );
    });
});
