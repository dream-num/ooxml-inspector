import { describe, expect, it } from 'vitest';
import { P188_NS, PRESENTATION_NS } from '../../../src/common/namespace.js';
import { parseAuthorsPart } from '../../../src/parts/authors/index.js';
import { part } from '../layout-master.js';

const id = '{A0000000-0000-4000-8000-000000000001}';
const attrs = `id="${id}" name=" A " userId="user" providerId="provider"`;
const author = `<author ${attrs}/>`;
function parse(body: string, ns = P188_NS) {
    return parseAuthorsPart(
        part(`<authorLst xmlns="${ns}" xmlns:p="${PRESENTATION_NS}">${body}</authorLst>`),
    );
}
describe('现代批注作者声明', () => {
    it('保留空列表、重复作者、缩写省略、显式空值和未知扩展', () => {
        expect(parse('').authors).toEqual([]);
        const model = parse(
            `${author}<author ${attrs} initials=""><extLst/></author><author ${attrs}><extLst><p:ext uri="other"><data/></p:ext></extLst></author>`,
        );
        expect(model.authors).toMatchObject([
            {
                id,
                name: ' A ',
                userId: 'user',
                providerId: 'provider',
                initials: undefined,
                extLst: undefined,
            },
            { id, initials: '', extLst: [] },
            { id, extLst: [{ type: 'unknown', uri: 'other' }] },
        ]);
        expect(model.diagnostics).toEqual([]);
    });
    it('小写标识保留大小写与原始词法诊断', () => {
        const raw = ` ${id.toLowerCase()} `;
        const model = parse(author.replace(id, raw));
        expect(model.authors[0]?.id).toBe(id.toLowerCase());
        expect(model.diagnostics).toMatchObject([{ code: 'INVALID_VALUE', rawValue: raw }]);
    });
    it('拒绝错误的根命名空间', () => {
        expect(() => parse('', PRESENTATION_NS)).toThrow(/authorLst/);
    });
    it.each([
        '<other/>',
        author.replace(id, 'x'),
        ...['name', 'id', 'providerId', 'userId'].map((key) =>
            author.replace(new RegExp(` ${key}="[^"]*"`), ''),
        ),
        ...['<extLst/><extLst/>', '<extLst mod="1"/>', '<other/>', '<extLst><p:ext/></extLst>'].map(
            (body) => `<author ${attrs}>${body}</author>`,
        ),
    ])('拒绝错误的作者声明 %#', (body) => {
        expect(() => parse(body)).toThrow(expect.objectContaining({ code: 'INVALID_AUTHORS' }));
    });
});
