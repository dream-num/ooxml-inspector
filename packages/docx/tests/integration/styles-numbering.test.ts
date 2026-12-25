import { XmlDocument, XmlError } from '@ooxml-inspector/xml';
import { strToU8 } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { type NumberingPart, type StylesPart, openDocument } from '../../src/index.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

const main = 'custom/text.xml';
const stylesPath = 'data/design.xml';
const numberingPath = 'data/lists.xml';

function relationship(
    kind: 'styles' | 'numbering',
    ns = word,
    id: string = kind,
    external = false,
) {
    const type = (ns === strictWord ? strictOffice : office).replace(/officeDocument$/, kind);
    const target = kind === 'styles' ? stylesPath : numberingPath;
    return `<Relationship Id="${id}" Type="${type}" ${external ? 'TargetMode="External" Target="https://example.org/file.xml"' : `Target="../${target}"`}/>`;
}

function open(relationships: string, entries: Record<string, Uint8Array> = {}, ns = word) {
    const type = ns === strictWord ? strictOffice : office;
    return openDocument(
        makePackage({
            path: main,
            relationships: `<Relationship Id="doc" Type="${type}" Target="${main}"/>`,
            xml: documentXml(
                `<w:body><w:p><w:pPr><w:pStyle w:val="P"/>
            <w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr></w:p></w:body>`,
                `w:conformance="${ns === strictWord ? 'transitional' : 'strict'}"`,
                ns,
            ),
            entries: {
                'custom/_rels/text.xml.rels': strToU8(
                    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`,
                ),
                ...entries,
            },
        }),
    );
}

describe('按主文档关系读取样式和编号', () => {
    it.each([word, strictWord])(
        '按主文档根命名空间选择关系，按路径缓存模型和 XML Tree %s',
        (ns) => {
            const other = ns === word ? strictWord : word;
            const stylesXml = `<w:styles xmlns:w="${ns}"><w:style w:type="paragraph" w:styleId="P"/></w:styles>`;
            const missingNum = ns === word ? '<w:num><w:abstractNumId w:val="8"/></w:num>' : '';
            const numberingXml = `<w:numbering xmlns:w="${ns}"><w:abstractNum w:abstractNumId="7"><w:lvl w:ilvl="0"><w:start w:val="3"/></w:lvl></w:abstractNum>
            <w:num w:numId="5"><w:abstractNumId w:val="7"/></w:num>${missingNum}</w:numbering>`;
            const spy = vi.spyOn(XmlDocument, 'parseBytes');
            try {
                const doc = open(
                    relationship('styles', ns) +
                        relationship('numbering', ns) +
                        relationship('styles', other, 'wrong1', true) +
                        relationship('numbering', other, 'wrong2', true),
                    { [stylesPath]: strToU8(stylesXml), [numberingPath]: strToU8(numberingXml) },
                    ns,
                );
                expect(doc.diagnostics()).toEqual([]);
                expect(doc.parts.document.body?.blocks[0]).toMatchObject({
                    paragraph: { pPr: { pStyle: 'P', numPr: { ilvl: 0, numId: 5 } } },
                });
                const styles: StylesPart | undefined = doc.parts.styles();
                if (!styles) throw new Error('缺少样式');
                expect(styles.path).toBe(`/${stylesPath}`);
                expect(styles.rawPart).toBe(doc.rawPackage.part(stylesPath));
                expect(styles.styles[0]?.styleId).toBe('P');
                expect(doc.parts.styles()).toBe(styles);
                expect(doc.diagnostics()).toEqual([]);
                const numbering: NumberingPart | undefined = doc.parts.numbering();
                if (!numbering) throw new Error('缺少编号');
                expect(numbering.path).toBe(`/${numberingPath}`);
                expect(numbering.rawPart).toBe(doc.rawPackage.part(numberingPath));
                expect(numbering.instances[0]).toMatchObject({ numId: 5, abstractNumId: 7 });
                expect(numbering.abstractNums[0]?.levels[0]?.start).toBe(3);
                expect(doc.parts.numbering()).toBe(numbering);
                expect(doc.diagnostics()).toStrictEqual(numbering.diagnostics);
                if (ns === word) {
                    expect(doc.diagnostics()).toMatchObject([
                        {
                            code: 'MISSING_REQUIRED_ATTRIBUTE',
                            path: numbering.path,
                            element: 'num',
                            attribute: 'numId',
                        },
                    ]);
                } else {
                    expect(doc.diagnostics()).toEqual([]);
                }
                expect(spy).not.toHaveBeenCalled();
                for (const [part, xml] of [
                    [styles, stylesXml],
                    [numbering, numberingXml],
                ] as const) {
                    part.rawPart.bytes().fill(0);
                    const tree = part.xmlDocument();
                    expect(tree.root.rawStr()).toBe(xml);
                    expect(part.xmlDocument()).toBe(tree);
                }
                expect(spy).toHaveBeenCalledTimes(2);
            } finally {
                spy.mockRestore();
            }
        },
    );

    it('关系缺失或变体不符时不按文件名猜测', () => {
        for (const rels of [
            '',
            relationship('styles', strictWord) + relationship('numbering', strictWord),
        ]) {
            const doc = open(rels, {
                'word/styles.xml': strToU8('<bad/>'),
                'word/numbering.xml': strToU8('<bad/>'),
            });
            expect(doc.parts.styles()).toBeUndefined();
            expect(doc.parts.numbering()).toBeUndefined();
            expect(doc.diagnostics()).toEqual([]);
        }
    });

    it('两个入口独立加载，诊断查询不触发损坏的样式 Part', () => {
        const doc = open(relationship('styles') + relationship('numbering'), {
            [stylesPath]: strToU8('<wrong/>'),
            [numberingPath]: strToU8(
                `<w:numbering xmlns:w="${word}"><w:num><w:abstractNumId w:val="7"/></w:num></w:numbering>`,
            ),
        });
        expect(doc.diagnostics()).toHaveLength(0);
        const numbering = doc.parts.numbering();
        expect(doc.diagnostics()).toHaveLength(1);
        expect(() => doc.parts.styles()).toThrowError(
            expect.objectContaining({ code: 'INVALID_STYLES' }),
        );
        expect(doc.diagnostics()).toStrictEqual(numbering?.diagnostics);
    });

    describe.each([
        ['styles', stylesPath, 'INVALID_STYLES'],
        ['numbering', numberingPath, 'INVALID_NUMBERING'],
    ] as const)('%s 失败边界', (kind, path, code) => {
        const rel = relationship(kind);
        const error = (file: string) =>
            expect.objectContaining({ name: 'DocxError', code, path: `/${file}` });

        it('重复关系即使指向同一目标也拒绝', () => {
            const doc = open(rel + relationship(kind, word, 'second'), {
                [path]: strToU8(`<w:${kind} xmlns:w="${word}"/>`),
            });
            expect(() => doc.parts[kind]()).toThrowError(error(main));
        });

        it('外部目标附源路径', () => {
            const doc = open(relationship(kind, word, 'outside', true));
            expect(() => doc.parts[kind]()).toThrowError(error(main));
        });

        it('悬空目标附规范化路径', () => {
            const doc = open(rel);
            expect(() => doc.parts[kind]()).toThrowError(error(path));
        });

        it('结构错误不缓存模型或诊断，重试成功后复用', () => {
            const valid = strToU8(`<w:${kind} xmlns:w="${word}"/>`);
            const doc = open(rel, { [path]: valid });
            const target = doc.rawPackage.part(path);
            if (!target) throw new Error('缺少目标');
            const invalid =
                kind === 'styles'
                    ? '<w:style/><w:docDefaults/>'
                    : '<w:num><w:abstractNumId w:val="7"/></w:num><w:abstractNum w:abstractNumId="7"/>';
            const spy = vi.spyOn(target, 'bytes');
            try {
                spy.mockReturnValueOnce(
                    strToU8(`<w:${kind} xmlns:w="${word}">${invalid}</w:${kind}>`),
                );
                expect(doc.diagnostics()).toEqual([]);
                expect(spy).not.toHaveBeenCalled();
                expect(() => doc.parts[kind]()).toThrowError(error(path));
                expect(doc.diagnostics()).toEqual([]);
                const loaded = doc.parts[kind]();
                expect(loaded?.path).toBe(`/${path}`);
                expect(doc.parts[kind]()).toBe(loaded);
                expect(spy).toHaveBeenCalledTimes(2);
                expect(doc.diagnostics()).toEqual([]);
            } finally {
                spy.mockRestore();
            }
        });

        it('拒绝错误的根元素和命名空间', () => {
            for (const xml of [`<w:document xmlns:w="${word}"/>`, `<${kind} xmlns="urn:wrong"/>`]) {
                const doc = open(rel, { [path]: strToU8(xml) });
                expect(() => doc.parts[kind]()).toThrowError(error(path));
            }
        });

        it('XML 语法和解码错误原样透出', () => {
            for (const bytes of [
                strToU8(`<w:${kind} xmlns:w="${word}">`),
                new Uint8Array([0xc3, 0x28]),
            ]) {
                const doc = open(rel, { [path]: bytes });
                expect(() => doc.parts[kind]()).toThrowError(XmlError);
                expect(doc.diagnostics()).toEqual([]);
            }
        });
    });
});
