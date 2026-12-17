import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS, SPREADSHEET_NS, X14, X15 } from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const sheetUri = '{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}';
const bookUri = '{BBE1A952-AA13-448E-AADC-164F8A28A991}';
const refs = '<a:slicerList><a:slicer r:id="s"/></a:slicerList>';
const caches = '<a:slicerCaches><a:slicerCache r:id="c"/></a:slicerCaches>';
function book(sheet = refs, workbook = caches, uri = bookUri, files: Record<string, string> = {}) {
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
        ...files,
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

const relationship =
    '<Relationship Id="s" Type="http://schemas.microsoft.com/office/2007/relationships/slicer" Target="views.xml"/>';
const rels = (body: string) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
const view = '<slicer name="Sales_x0020_A" cache="Sales" rowHeight="0"/>';
function sheet(body: string, rel = relationship, list = refs) {
    return book(list, caches, bookUri, {
        'views.xml': `<slicers xmlns="${X14}" xmlns:x="${SPREADSHEET_NS}">${body}</slicers>`,
        '_rels/sheet.xml.rels': rels(rel),
    }).worksheetAt(0)?.parts;
}
it('显式默认值、未知扩展和重复引用', () => {
    const body = view.replace(
        '/>',
        ' columnCount="1" showCaption="true" lockedPosition="0" startItem="0" level="0" uid="ignored"><extLst><x:ext uri="other"/></extLst></slicer>',
    );
    const parts = sheet(
        body,
        relationship,
        refs.replace('</a:slicerList>', '<a:slicer r:id="s"/></a:slicerList>'),
    );
    const result = parts?.slicers();
    expect(result).toHaveLength(2);
    expect(result).toBe(parts?.slicers());
    expect(result?.[0]).toBe(result?.[1]);
    expect(result?.[0]?.slicers).toMatchObject([
        {
            name: 'Sales A',
            uid: undefined,
            startItem: 0,
            columnCount: 1,
            level: 0,
            lockedPosition: false,
            showCaption: true,
            extLst: [{ type: 'unknown', uri: 'other' }],
        },
    ]);
});
it.each([
    '',
    view.replace('rowHeight', 'other'),
    view.replace('name', 'other'),
    view.replace('cache', 'other'),
    view.replace('rowHeight="0"', 'rowHeight="-1"'),
    '<x:slicer/>',
    ...[
        'caption=""',
        'columnCount="0"',
        'columnCount="20001"',
        'showCaption="yes"',
        'xmlns:u="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10" u:uid="x"',
        'xmlns:u="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10" u:uid="&#xA0;{BC48BC5C-E315-6E48-8CB3-664B4B915ACC}"',
    ].map((s) => view.replace('/>', ` ${s}/>`)),
])('延迟拒绝非法切片器 %s', (body) => {
    const parts = sheet(body);
    expect(() => parts?.slicers()).toThrowError(
        expect.objectContaining({ code: 'INVALID_SLICERS', path: '/views.xml' }),
    );
});
it.each([
    '',
    relationship.replace('/slicer"', '/slicerCache"'),
    relationship.replace('/>', ' TargetMode="External"/>'),
    relationship.replace('views.xml', 'missing.xml'),
])('拒绝无效视图关系 %s', (rel) => {
    const parts = sheet(view, rel);
    expect(() => parts?.slicers()).toThrowError(
        expect.objectContaining({ code: 'INVALID_SLICERS' }),
    );
});

const withUid = view.replace(
    '/>',
    ' xmlns:u="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10" u:uid="{BC48BC5C-E315-6E48-8CB3-664B4B915ACC}"/>',
);
it.each([
    withUid + view,
    withUid + withUid,
    view.replace('Sales_x0020_A', 'a'.repeat(32768)),
    view.replace('/>', '><extLst/><extLst/></slicer>'),
])('拒绝同一视图集合中的非法声明 %#', (body) => {
    const parts = sheet(body);
    expect(() => parts?.slicers()).toThrowError(
        expect.objectContaining({ code: 'INVALID_SLICERS' }),
    );
});
it('不同关系指向同一视图文件时复用解析结果', () => {
    const parts = sheet(
        view,
        relationship + relationship.replace('Id="s"', 'Id="t"'),
        refs.replace('</a:slicerList>', '<a:slicer r:id="t"/></a:slicerList>'),
    );
    const loaded = parts?.slicers();
    expect(loaded).toHaveLength(2);
    expect(loaded?.[0]).toBe(loaded?.[1]);
});
it('后续引用失效时不缓存部分结果', () => {
    const parts = sheet(
        view,
        relationship,
        refs.replace('</a:slicerList>', '<a:slicer r:id="missing"/></a:slicerList>'),
    );
    for (let i = 0; i < 2; i++)
        expect(() => parts?.slicers()).toThrowError(
            expect.objectContaining({ code: 'INVALID_SLICERS', path: '/sheet.xml' }),
        );
});
