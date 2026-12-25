import { XmlDocument, XmlError } from '@ooxml-inspector/xml';
import { strToU8 } from 'fflate';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
    DocxError,
    DrawingMlError,
    type FooterPart,
    type HeaderPart,
    type SettingsPart,
    type ThemePart,
    openDocument,
} from '../../src/index.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

const main = 'custom/main.xml';
const paths = {
    settings: 'data/options.xml',
    header: 'word/header1.xml',
    footer: 'data/bottom.xml',
    theme: 'data/colors.xml',
};
type Kind = keyof typeof paths;

function relNs(ns: string) {
    return (ns === strictWord ? strictOffice : office).replace(/\/officeDocument$/, '');
}

function rel(kind: Kind, ns = word, id: string = kind, target = `../${paths[kind]}`) {
    const mode = target.startsWith('https:') ? 'TargetMode="External"' : '';
    return `<Relationship Id="${id}" Type="${relNs(ns)}/${kind}" Target="${target}" ${mode}/>`;
}

function open(rels: string, files: Record<string, string> = {}, ns = word, body = '') {
    return openDocument(
        makePackage({
            path: main,
            relationships: `<Relationship Id="doc" Type="${relNs(ns)}/officeDocument" Target="${main}"/>`,
            xml: documentXml(
                `<w:body>${body}</w:body>`,
                `xmlns:r="${relNs(ns)}" w:conformance="${ns === word ? 'strict' : 'transitional'}"`,
                ns,
            ),
            entries: {
                'custom/_rels/main.xml.rels': strToU8(
                    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
                ),
                ...Object.fromEntries(
                    Object.entries(files).map(([path, xml]) => [path, strToU8(xml)]),
                ),
            },
        }),
    );
}

function themeXml(ns: string, defaults = '') {
    const drawing =
        ns === word
            ? 'http://schemas.openxmlformats.org/drawingml/2006/main'
            : 'http://purl.oclc.org/ooxml/drawingml/main';
    const colors = 'dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'
        .split(' ')
        .map((slot) => `<a:${slot}><a:srgbClr val="123456"/></a:${slot}>`)
        .join('');
    const font = '<a:latin typeface="Latin"/><a:ea typeface=""/><a:cs typeface=""/>';
    return `<a:theme xmlns:a="${drawing}" name="Custom"><a:themeElements>
        <a:clrScheme name="Palette">${colors}</a:clrScheme>
        <a:fontScheme name="Fonts"><a:majorFont>${font}</a:majorFont><a:minorFont>${font}</a:minorFont></a:fontScheme>
        <a:fmtScheme><a:fillStyleLst>${'<a:noFill/>'.repeat(3)}</a:fillStyleLst>
        <a:lnStyleLst>${'<a:ln/>'.repeat(3)}</a:lnStyleLst>
        <a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst>
        <a:bgFillStyleLst>${'<a:noFill/>'.repeat(3)}</a:bgFillStyleLst></a:fmtScheme>
        </a:themeElements>${defaults}</a:theme>`;
}

function targets(ns: string) {
    return {
        [paths.header]: `<w:hdr xmlns:w="${ns}"><w:p/><w:tbl><w:tblPr/><w:tblGrid/></w:tbl></w:hdr>`,
        [paths.footer]: `<w:ftr xmlns:w="${ns}"><w:p/></w:ftr>`,
        [paths.settings]: `<w:settings xmlns:w="${ns}"><w:evenAndOddHeaders/></w:settings>`,
        [paths.theme]: themeXml(ns),
    };
}

afterEach(() => vi.restoreAllMocks());

describe('从主文档按需读取设置、页眉页脚和主题', () => {
    it.each([word, strictWord])('两节经不同关系指向同一页眉，复用模型与 XML Tree %s', (ns) => {
        const other = ns === word ? strictWord : word;
        const files = targets(ns);
        const treeSpy = vi.spyOn(XmlDocument, 'parseBytes');
        const doc = open(
            rel('settings', ns) +
                rel('theme', ns) +
                rel('header', ns, 'h1') +
                rel('header', ns, 'h2', '../word/extra/../header1.xml') +
                rel('footer', ns, 'f') +
                rel('header', ns, 'unused', 'missing.xml') +
                rel('footer', ns, 'orphan', 'https://example.org/') +
                rel('theme', other, 'wrongTheme') +
                rel('settings', other, 'wrongSettings'),
            files,
            ns,
            `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="h1"/></w:sectPr></w:pPr></w:p>
            <w:sectPr><w:headerReference w:type="even" r:id="h2"/><w:footerReference w:type="default" r:id="f"/></w:sectPr>`,
        );
        const body = doc.parts.document.body;
        const first = body?.blocks[0];
        if (first?.type !== 'paragraph') throw new Error('缺少首段');
        const h1 = first.paragraph.pPr?.sectPr?.headerReferences[0];
        const h2 = body?.sectPr?.headerReferences[0];
        const f = body?.sectPr?.footerReferences[0];
        if (!h1 || !h2 || !f) throw new Error('缺少页眉页脚引用');
        const header: HeaderPart = doc.parts.header(h1.rId);
        expect(doc.parts.header(h2.rId)).toBe(header);
        expect(header.blocks.map((b) => b.type)).toEqual(['paragraph', 'table']);
        const footer: FooterPart = doc.parts.footer(f.rId);
        expect(doc.parts.footer(f.rId)).toBe(footer);
        expect(footer.blocks[0]?.type).toBe('paragraph');
        const settings: SettingsPart | undefined = doc.parts.settings();
        const theme: ThemePart | undefined = doc.parts.theme();
        if (!settings || !theme) throw new Error('缺少设置或主题');
        expect(settings.evenAndOddHeaders).toBe(true);
        expect(theme.name).toBe('Custom');
        expect(theme.themeElements.fontScheme.majorFont.latin.typeface).toBe('Latin');
        expect(doc.parts.settings()).toBe(settings);
        expect(doc.parts.theme()).toBe(theme);
        expect(treeSpy).not.toHaveBeenCalled();
        for (const part of [header, footer, settings, theme]) {
            expect(part.rawPart).toBe(doc.rawPackage.part(part.path));
            part.rawPart.bytes().fill(0);
            const tree = part.xmlDocument();
            expect(tree.root.rawStr()).toBe(files[part.path.slice(1)]);
            expect(part.xmlDocument()).toBe(tree);
        }
        expect(treeSpy).toHaveBeenCalledTimes(4);
        expect(doc.diagnostics()).toEqual([]);
    });

    it('无匹配关系时不猜测路径，缓存缺失结果', () => {
        const doc = open(rel('settings', strictWord) + rel('theme', strictWord), {
            'word/settings.xml': '<bad/>',
            'word/theme/theme1.xml': '<bad/>',
        });
        const spy = vi.spyOn(doc.rawPart, 'relationships');
        for (let i = 0; i < 2; i++) {
            expect(doc.parts.settings()).toBeUndefined();
            expect(doc.parts.theme()).toBeUndefined();
        }
        expect(spy).toHaveBeenCalledTimes(2);
    });

    it('仅聚合已加载的主题诊断，重复访问不重复登记', () => {
        const defaults = `<a:objectDefaults><a:spDef><a:spPr><a:extLst>
            <a:ext uri="{91240B29-F687-4F45-9708-019B960494DF}">
            <h:hiddenLine xmlns:h="http://schemas.microsoft.com/office/drawing/2010/main"><a:grpFill/></h:hiddenLine>
            </a:ext></a:extLst></a:spPr><a:bodyPr/><a:lstStyle/></a:spDef></a:objectDefaults>`;
        const doc = open(rel('settings') + rel('theme'), {
            [paths.settings]: '<wrong/>',
            [paths.theme]: themeXml(word, defaults),
        });
        expect(doc.diagnostics()).toEqual([]);
        const theme = doc.parts.theme();
        expect(theme?.diagnostics).toMatchObject([
            { path: `/${paths.theme}`, code: 'UNEXPECTED_ELEMENT', element: 'grpFill' },
        ]);
        expect(doc.parts.theme()).toBe(theme);
        expect(() => doc.parts.settings()).toThrowError(DocxError);
        expect(doc.diagnostics()).toStrictEqual(theme?.diagnostics);
    });

    describe.each([
        ['header', 'INVALID_HEADER', `<w:hdr xmlns:w="${word}"><w:sectPr/></w:hdr>`],
        ['footer', 'INVALID_FOOTER', `<w:ftr xmlns:w="${word}"><w:sectPr/></w:ftr>`],
        [
            'settings',
            'INVALID_SETTINGS',
            `<w:settings xmlns:w="${word}"><w:defaultTabStop/></w:settings>`,
        ],
        [
            'theme',
            'INVALID_THEME',
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>',
        ],
    ] as const)('%s 错误边界', (kind, code, invalid) => {
        const path = paths[kind];
        const errorType = kind === 'theme' ? DrawingMlError : DocxError;
        const error = (file: string) =>
            expect.objectContaining({ name: errorType.name, code, path: `/${file}` });
        const load = (doc: ReturnType<typeof open>) => doc.parts[kind](kind);

        if (kind === 'header' || kind === 'footer') {
            it('拒绝缺失、类型错误或变体不符的关系', () => {
                for (const rels of [
                    '',
                    rel(kind === 'header' ? 'footer' : 'header', word, kind),
                    rel(kind, strictWord),
                ]) {
                    const doc = open(rels, targets(word));
                    expect(() => load(doc)).toThrowError(error(main));
                }
            });
        } else {
            it('拒绝重复指向同一 Part 的单值关系', () => {
                const doc = open(rel(kind) + rel(kind, word, 'duplicate'), targets(word));
                expect(() => load(doc)).toThrowError(error(main));
            });
        }

        it('外部关系附主文档路径，悬空关系附规范化目标路径', () => {
            const external = open(rel(kind, word, kind, 'https://example.org/'));
            expect(() => load(external)).toThrowError(error(main));
            const missing = open(rel(kind));
            expect(() => load(missing)).toThrowError(error(path));
        });

        it('结构错误不缓存，重试成功后复用', () => {
            const doc = open(rel(kind), targets(word));
            const target = doc.rawPackage.part(path);
            if (!target) throw new Error('缺少目标');
            const spy = vi.spyOn(target, 'bytes').mockReturnValueOnce(strToU8(invalid));
            expect(doc.diagnostics()).toEqual([]);
            expect(spy).not.toHaveBeenCalled();
            expect(() => load(doc)).toThrowError(error(path));
            expect(doc.diagnostics()).toEqual([]);
            const model = load(doc);
            expect(model?.path).toBe(`/${path}`);
            expect(load(doc)).toBe(model);
            expect(spy).toHaveBeenCalledTimes(2);
        });

        it('拒绝错误根和命名空间，沿用各层 XML 错误边界', () => {
            const valid = targets(word)[path];
            if (!valid) throw new Error('缺少测试 XML');
            for (const xml of [
                '<wrong/>',
                valid.replace(/xmlns:(w|a)="[^"]+"/, 'xmlns:$1="urn:other"'),
            ]) {
                const doc = open(rel(kind), { [path]: xml });
                expect(() => load(doc)).toThrowError(errorType);
                expect(() => load(doc)).toThrowError(error(path));
            }
            const malformed = open(rel(kind), { [path]: valid.slice(0, valid.lastIndexOf('</')) });
            expect(() => load(malformed)).toThrowError(kind === 'theme' ? error(path) : XmlError);
        });
    });
});

describe('分节门面', () => {
    it.each([word, strictWord])('按页别读取本节显式引用，不检查开关或继承上一节 %s', (ns) => {
        const types = ['default', 'first', 'even'] as const;
        const files: Record<string, string> = {
            [paths.settings]: `<w:settings xmlns:w="${ns}"><w:evenAndOddHeaders w:val="0"/></w:settings>`,
        };
        let rels = rel('settings', ns);
        let refs = '';
        for (const type of types) {
            for (const kind of ['header', 'footer'] as const) {
                const id = kind + type;
                const tag = kind === 'header' ? 'hdr' : 'ftr';
                refs += `<w:${kind}Reference w:type="${type}" r:id="${id}"/>`;
                rels += rel(kind, ns, id, `../data/${id}.xml`);
                files[`data/${id}.xml`] = `<w:${tag} xmlns:w="${ns}"/>`;
            }
        }
        const doc = open(
            rels,
            files,
            ns,
            `<w:p><w:pPr><w:sectPr>${refs}<w:titlePg w:val="0"/></w:sectPr></w:pPr></w:p><w:sectPr/>`,
        );
        const settings = vi.spyOn(doc.parts, 'settings');
        const [section, last] = doc.sections();
        if (!section || !last) throw new Error('缺少分节');
        expect(section.header()?.path).toBe('/data/headerdefault.xml');
        expect(section.footer()?.path).toBe('/data/footerdefault.xml');
        for (const type of types) {
            expect(section.header(type)).toBe(doc.parts.header(`header${type}`));
            expect(section.footer(type)).toBe(doc.parts.footer(`footer${type}`));
            expect(last.header(type)).toBeUndefined();
            expect(last.footer(type)).toBeUndefined();
        }
        expect(settings).not.toHaveBeenCalled();
    });

    it('只解引用首个匹配项，缺少默认页别时不改选其他页别', () => {
        const doc = open(
            rel('header') + rel('footer'),
            targets(word),
            word,
            `<w:sectPr>
            <w:headerReference w:type="even" r:id="header"/><w:headerReference w:type="even" r:id="bad"/>
            <w:footerReference w:type="first" r:id="footer"/><w:footerReference w:type="first" r:id="bad"/>
        </w:sectPr>`,
        );
        const section = doc.sections()[0];
        if (!section) throw new Error('缺少末节');
        expect(section.header()).toBeUndefined();
        expect(section.footer()).toBeUndefined();
        expect(section.header('even')).toBe(doc.parts.header('header'));
        expect(section.footer('first')).toBe(doc.parts.footer('footer'));
    });

    it.each([word, strictWord])('访问时才检查关系，首条损坏时抛错且不改选后续引用 %s', (ns) => {
        const doc = open(
            rel('header', ns) + rel('footer', ns) + rel('footer', ns, 'dangling', 'missing.xml'),
            targets(ns),
            ns,
            `<w:sectPr>
                <w:headerReference w:type="default" r:id="missing"/>
                <w:headerReference w:type="default" r:id="header"/>
                <w:footerReference w:type="even" r:id="dangling"/>
                <w:footerReference w:type="default" r:id="footer"/>
            </w:sectPr>`,
        );
        const section = doc.sections()[0];
        if (!section) throw new Error('缺少末节');
        expect(section.header('first')).toBeUndefined();
        expect(section.footer()).toBe(doc.parts.footer('footer'));
        for (let i = 0; i < 2; i++) {
            expect(() => section.header()).toThrowError(
                expect.objectContaining({
                    name: 'DocxError',
                    code: 'INVALID_HEADER',
                    path: `/${main}`,
                }),
            );
            expect(() => section.footer('even')).toThrowError(
                expect.objectContaining({
                    name: 'DocxError',
                    code: 'INVALID_FOOTER',
                    path: '/custom/missing.xml',
                }),
            );
        }
    });
});
