import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS, SPREADSHEET_NS, X14, X15 } from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const sheetUri = '{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}';
const bookUri = '{BBE1A952-AA13-448E-AADC-164F8A28A991}';
const refs = '<a:slicerList><a:slicer r:id="s"/></a:slicerList>';
const caches = '<a:slicerCaches><a:slicerCache r:id="c"/></a:slicerCaches>';
function book(sheet = refs, workbook = caches, uri = bookUri) {
    const ns = `xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:a="${X14}" xmlns:b="${X15}"`;
    const rel = (id: string, type: string, target: string) =>
        `<Relationship Id="${id}" Type="${OFFICE_REL_NS}/${type}" Target="${target}"/>`;
    const wrap = (body: string) =>
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
    const xml: Record<string, string> = {
        '[Content_Types].xml':
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
        '_rels/.rels': wrap(rel('book', 'officeDocument', 'book.xml')),
        '_rels/book.xml.rels': wrap(rel('sheet', 'worksheet', 'sheet.xml')),
        'book.xml': `<workbook ${ns}><sheets><sheet name="A" sheetId="1" r:id="sheet"/></sheets><extLst><ext uri="${uri}">${workbook}</ext><ext uri="other">${caches}</ext></extLst></workbook>`,
        'sheet.xml': `<worksheet ${ns}><sheetData/><extLst><ext uri="${sheetUri}">${sheet}</ext></extLst></worksheet>`,
    };
    return openWorkbook(
        zipSync(Object.fromEntries(Object.entries(xml).map(([k, v]) => [k, strToU8(v)]))),
    );
}
it('未知 URI 不按同名载荷识别', () => {
    expect(book().parts.workbook.extLst.map((ext) => ext.type)).toEqual([
        'slicerCaches',
        'unknown',
    ]);
});
it.each([
    '',
    '<a:slicerList/>',
    refs + refs,
    refs.replace('/>', '><a:slicer/></a:slicer>'),
    refs.replace('r:id="s"', 'r:id=" "'),
    refs.replace('r:id', 'id'),
    refs.replace('a:slicer ', 'b:slicer '),
])('工作表拒绝无效引用 %s', (body) => {
    expect(() => book(body).worksheetAt(0)).toThrowError(
        expect.objectContaining({ code: 'INVALID_WORKSHEET', path: '/sheet.xml' }),
    );
});
it.each([
    '',
    '<a:slicerCaches/>',
    caches + caches,
    caches.replace('r:id', 'id'),
    caches.replace('/>', '><a:slicerCache/></a:slicerCache>'),
    caches.replace('r:id="c"', 'r:id=" "'),
    caches.replaceAll('a:slicerCaches', 'b:slicerCaches'),
])('工作簿拒绝无效引用 %s', (body) => {
    expect(() => book(refs, body)).toThrowError(
        expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/book.xml' }),
    );
});

it('保留扩展 URI 的大小写、关系声明顺序和重复项，无需目标 Part', () => {
    const ids = ['z', 'a', 'z'];
    const list = (name: string) => ids.map((id) => `<a:${name} r:id="${id}"/>`).join('');
    const uri = bookUri.toLowerCase();
    const wb = book(
        `<a:slicerList>${list('slicer')}</a:slicerList>`,
        `<a:slicerCaches>${list('slicerCache')}</a:slicerCaches>`,
        uri,
    );
    const expected = ids.map((rId) => ({ rId }));
    expect(wb.parts.workbook.extLst[0]).toEqual({
        type: 'slicerCaches',
        uri,
        namespace: X14,
        slicerCaches: expected,
    });
    expect(wb.worksheetAt(0)?.parts.worksheet.extLst[0]).toEqual({
        type: 'slicerList',
        uri: sheetUri,
        slicers: expected,
    });
});

it('工作簿遇到工作表的扩展 URI 时按未知扩展保留', () => {
    const ext = book(refs, refs, sheetUri).parts.workbook.extLst[0];
    if (ext?.type !== 'unknown') throw new Error('缺少未知扩展');
    expect(ext.node.child('slicerList', X14)).toBeDefined();
});

it('x15 缓存容器要求 x14 子引用', () => {
    const uri = '{46BE6895-7355-4a93-B00E-2C351335B9C9}';
    expect(() => book(refs, caches.replaceAll('a:', 'b:'), uri)).toThrowError(
        expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/book.xml' }),
    );
});
