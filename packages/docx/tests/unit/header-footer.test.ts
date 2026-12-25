import { openPackage } from '@ooxml-inspector/opc';
import { describe, expect, it } from 'vitest';
import { parseFooterPart, parseHeaderPart } from '../../src/parts/header-footer/index.js';
import { makePackage, office, strictOffice, strictWord, word } from '../package.js';

describe.each([
    ['hdr', parseHeaderPart, 'INVALID_HEADER'],
    ['ftr', parseFooterPart, 'INVALID_FOOTER'],
] as const)('w:%s', (name, read, code) => {
    const path = `word/${name}.xml`;
    const error = expect.objectContaining({ name: 'DocxError', code, path: `/${path}` });
    function parse(children: string, ns = word, root: string = name) {
        const rel = (ns === word ? office : strictOffice).replace(/\/officeDocument$/, '');
        const xml = `<w:${root} xmlns:w="${ns}" xmlns:r="${rel}">${children}</w:${root}>`;
        const part = openPackage(makePackage({ path, xml })).part(path);
        if (!part) throw new Error('测试包缺少页眉或页脚');
        return read(part);
    }

    it.each([word, strictWord])('接受空根，按宿主解析直属段落、表格和超链接 %s', (ns) => {
        expect(parse('', ns).blocks).toEqual([]);
        const part = parse(
            `<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt><w:p><w:hyperlink r:id="link"/></w:p>
            <w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p><w:r><w:t>H</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:altChunk/><w:p/>`,
            ns,
        );
        expect(part.blocks).toMatchObject([
            { type: 'sdt', sdtContent: [{ type: 'paragraph' }] },
            { type: 'paragraph', paragraph: { content: [{ type: 'hyperlink', rId: 'link' }] } },
            {
                type: 'table',
                table: {
                    rows: [
                        {
                            cells: [
                                {
                                    blocks: [
                                        {
                                            type: 'paragraph',
                                            paragraph: {
                                                content: [{ run: { content: [{ text: 'H' }] } }],
                                            },
                                        },
                                    ],
                                },
                            ],
                        },
                    ],
                },
            },
            { type: 'paragraph', paragraph: { content: [] } },
        ]);
        expect(part.diagnostics).toEqual([]);
    });

    it('错误的根、命名空间与 Strict 专属限制透出宿主错误', () => {
        expect(() => parse('', word, name === 'hdr' ? 'ftr' : 'hdr')).toThrowError(error);
        expect(() => parse('', 'urn:wrong')).toThrowError(error);
        expect(() => parse('<w:p><w:r><w:pict/></w:r></w:p>', strictWord)).toThrowError(error);
    });

    it.each(['<w:p/><w:sectPr/>', '<w:tcPr/>', '<w:r/>', '<w:tbl/>'])(
        '拒绝非法块结构 %s',
        (xml) => {
            expect(() => parse(xml)).toThrowError(error);
        },
    );
});
