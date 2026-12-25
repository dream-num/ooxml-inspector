import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
    X14,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews';
const rel = 'http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView';
const id = '{11111111-1111-4111-8111-111111111111}';
const fid = '{22222222-2222-4222-8222-222222222222}';
const guid = '{33333333-3333-4333-8333-333333333333}';
const name = '_x0041_';
const view = (body = '', label = name, key = id) =>
    `<namedSheetView id="${key}" name="${label}">${body}</namedSheetView>`;
const filter = (body = '') =>
    `<nsvFilter filterId="${fid}" ref="A1:B4" tableId="0">${body}</nsvFilter>`;
const column = (body = '') => `<columnFilter colId="1" id="${guid}">${body}</columnFilter>`;
const rules = (body = '') => `<sortRules>${body}</sortRules>`;
const rule = (body = '') => `<sortRule colId="3">${body}</sortRule>`;
const ext = '<extLst><x:ext uri="u"><v:value/></x:ext></extLst>';
const dxf = '<dxf><x:font><x:b/></x:font><x:extLst><x:ext uri="dxf"/></x:extLst></dxf>';
const color = '<filter colId="4"><x:colorFilter dxfId="2"/></filter>';
const relation = (target = 'n.xml', rid = 'n', mode = '') =>
    `<Relationship Id="${rid}" Type="${rel}" Target="${target}" ${mode}/>`;
const broken = 'INVALID_NAMED_SHEET_VIEWS';
function book(body: string, edges = relation(), strict = false, rootNs = ns) {
    const x = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const r = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const rels = (data: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${data}</Relationships>`,
        );
    const sheet = strToU8(
        `<worksheet xmlns="${x}"><sheetData/><autoFilter ref="A1:B4"/></worksheet>`,
    );
    return openWorkbook(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
            ),
            '_rels/.rels': rels(`<Relationship Id="b" Type="${r}/officeDocument" Target="b.xml"/>`),
            'b.xml': strToU8(
                `<workbook xmlns="${x}" xmlns:r="${r}"><sheets><sheet name="A" sheetId="1" r:id="s"/><sheet name="B" sheetId="2" r:id="b"/></sheets></workbook>`,
            ),
            '_rels/b.xml.rels': rels(
                `<Relationship Id="s" Type="${r}/worksheet" Target="s.xml"/><Relationship Id="b" Type="${r}/worksheet" Target="b2.xml"/>`,
            ),
            's.xml': sheet,
            'b2.xml': sheet,
            '_rels/s.xml.rels': rels(edges),
            '_rels/b2.xml.rels': rels(edges),
            'n.xml': strToU8(
                `<namedSheetViews xmlns="${rootNs}" xmlns:x="${x}" xmlns:x14="${X14}" xmlns:v="urn:future" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006">${body}</namedSheetViews>`,
            ),
        }),
    );
}
function read(body: string, strict = false) {
    return book(body, relation(), strict).worksheetAt(0)?.parts.namedSheetViews();
}
describe('命名视图的工作表关系', () => {
    it('隐式关系缺失时忽略孤立目标和其他类型', () => {
        expect(book(view(), '').worksheetAt(0)?.parts.namedSheetViews()).toBeUndefined();
        expect(
            book(view(), relation().replace('namedSheetView', 'namedSheetViews'))
                .worksheetAt(0)
                ?.parts.namedSheetViews(),
        ).toBeUndefined();
    });
    it('按路径跨工作表复用，空部件有别于省略', () => {
        const wb = book('');
        const p = wb.worksheetAt(0)?.parts.namedSheetViews();
        expect(p?.namedSheetViews).toEqual([]);
        expect(p).toBe(wb.worksheetAt(1)?.parts.namedSheetViews());
        expect(p?.xmlDocument()).toBe(p?.xmlDocument());
    });
    it.each([
        [relation() + relation('n.xml', 't'), '/s.xml'],
        [relation('missing.xml'), '/missing.xml'],
        [relation('https://example.org', 'e', 'TargetMode="External"'), '/s.xml'],
    ])('按需报告重复、悬空或外部关系 %#', (edges, path) => {
        const ws = book(view(), edges).worksheetAt(0);
        expect(ws?.parts.worksheet.autoFilter?.ref).toBe('A1:B4');
        expect(() => ws?.parts.namedSheetViews()).toThrowError(
            expect.objectContaining({ code: broken, path }),
        );
    });
    it('错误根命名空间不解析为命名视图', () => {
        expect(() =>
            book(view(), relation(), false, SPREADSHEET_NS).worksheetAt(0)?.parts.namedSheetViews(),
        ).toThrowError(expect.objectContaining({ code: broken, path: '/n.xml' }));
    });
});
describe('视图内的筛选和排序', () => {
    it.each([false, true])(
        '保留列筛选、内联格式、普通和富值排序与各级扩展，Strict=%s',
        (strict) => {
            const sort = `<sortRules caseSensitive="0" sortMethod="pinYin">${rule('<sortCondition ref="A1:A4" sortBy="icon" iconSet="3Stars" iconId="0"/>')}${rule(`${dxf}<richSortCondition ref="B1:B4" sortBy="cellColor" dxfId="4" descending="1" customList="a_x0020_b" richSortKey="A_x0020_B"/>`)}${ext}</sortRules>`;
            const result = read(
                view(filter(column(dxf + color + ext) + sort + ext) + ext) +
                    view('', 'Other', guid) +
                    ext,
                strict,
            );
            expect(result?.extLst[0]?.node.rawStr()).toContain('<v:value/>');
            expect(result?.namedSheetViews.map((v) => v.name)).toEqual([name, 'Other']);
            const v = result?.namedSheetViews[0];
            expect(v).toMatchObject({ id, extLst: [{ uri: 'u' }] });
            const item = v?.nsvFilters[0];
            expect(item).toMatchObject({
                filterId: fid,
                ref: 'A1:B4',
                tableId: 0,
                extLst: [{ uri: 'u' }],
                columnFilters: [
                    {
                        colId: 1,
                        id: guid,
                        dxf: { extLst: [{ uri: 'dxf' }] },
                        filters: [{ colId: 4, colorFilter: { dxfId: 2 } }],
                        extLst: [{ uri: 'u' }],
                    },
                ],
            });
            expect(item?.sortRules).toMatchObject({
                caseSensitive: false,
                sortMethod: 'pinYin',
                extLst: [{ uri: 'u' }],
                rules: [
                    {
                        colId: 3,
                        condition: {
                            type: 'sortCondition',
                            iconSet: '3Stars',
                            iconId: 0,
                            descending: undefined,
                        },
                    },
                    {
                        dxf: { extLst: [{ uri: 'dxf' }] },
                        condition: {
                            type: 'richSortCondition',
                            dxfId: 4,
                            customList: 'a b',
                            richSortKey: 'A B',
                            descending: true,
                        },
                    },
                ],
            });
        },
    );
    it('保留空列、无条件排序规则和零值，允许不指定视图范围和表格 ID', () => {
        const v = read(
            view(`<nsvFilter filterId="${fid}">${column()}${rules(rule().repeat(64))}</nsvFilter>`),
        )?.namedSheetViews[0]?.nsvFilters[0];
        expect(v).toMatchObject({
            ref: undefined,
            tableId: undefined,
            columnFilters: [{ colId: 1, id: guid, filters: [] }],
            sortRules: { sortMethod: undefined, caseSensitive: undefined },
        });
        expect(v?.sortRules?.rules).toHaveLength(64);
        expect(v?.sortRules?.rules[0]).toEqual({
            colId: 3,
            id: undefined,
            dxf: undefined,
            condition: undefined,
        });
    });
    it.each([false, true])(
        '列筛选的兼容分支使用内部 SpreadsheetML 命名空间，Strict=%s',
        (strict) => {
            const alt =
                '<m:AlternateContent><m:Choice Requires="x14"><x:filters><x14:filter val="long"/></x:filters></m:Choice><m:Fallback><x:filters><x:filter val="short"/></x:filters></m:Fallback></m:AlternateContent>';
            const r = read(view(filter(column(`<filter colId="1">${alt}</filter>`))), strict);
            const c = r?.namedSheetViews[0]?.nsvFilters[0]?.columnFilters[0]?.filters[0];
            expect(c?.alternateContent).toMatchObject({
                choices: [{ requiresNamespaces: [X14], filters: { filters: [{ val: 'long' }] } }],
                fallback: { filters: { filters: [{ val: 'short' }] } },
            });
        },
    );
    it('富值条件的 dxfId 与内联格式分别保留', () => {
        const condition = '<richSortCondition ref="B2:B4" sortBy="cellColor" dxfId="0"/>';
        const result = read(view(filter(rules(rule(condition)))));
        expect(result?.namedSheetViews[0]?.nsvFilters[0]?.sortRules?.rules[0]).toMatchObject({
            dxf: undefined,
            condition: { type: 'richSortCondition', dxfId: 0 },
        });
    });
    it('列内未建模颜色条件可通过原始 XML 核查，不误拒已有格式', () => {
        const alt =
            '<m:AlternateContent><m:Choice Requires="v"><v:value/></m:Choice><m:Fallback><x:colorFilter dxfId="2"/></m:Fallback></m:AlternateContent>';
        const result = read(view(filter(column(`${dxf}<filter colId="0">${alt}</filter>`))));
        expect(result?.namedSheetViews[0]?.nsvFilters[0]?.columnFilters[0]?.dxf).toBeDefined();
        expect(result?.xmlDocument().root.rawStr()).toContain(alt);
    });
    it.each([false, true])('嵌入内容不混用两版 SpreadsheetML，Strict=%s', (strict) => {
        const other = strict ? SPREADSHEET_NS : SPREADSHEET_STRICT_NS;
        const alt = `<m:AlternateContent xmlns:y="${other}"><m:Choice Requires="x14"><x:filters><x14:filter val="a"/></x:filters></m:Choice><m:Fallback><y:filters><y:filter val="b"/></y:filters></m:Fallback></m:AlternateContent>`;
        for (const body of [
            view(filter(column(`<filter colId="0">${alt}</filter>`))),
            `<extLst><x:ext uri="a"/><ext xmlns="${other}" uri="b"/></extLst>`,
            `${view(filter(column(dxf + color)))}<extLst><ext xmlns="${other}" uri="b"/></extLst>`,
        ]) {
            expect(() => read(body, strict)).toThrowError(
                expect.objectContaining({ code: broken, path: '/n.xml' }),
            );
        }
    });
    it('普通颜色排序保留显式零格式编号和内联字体', () => {
        const condition = '<sortCondition ref="A2:A4" sortBy="cellColor" dxfId="0"/>';
        const result = read(view(filter(rules(rule(dxf + condition)))));
        expect(result?.namedSheetViews[0]?.nsvFilters[0]?.sortRules?.rules[0]).toMatchObject({
            dxf: { font: { b: true } },
            condition: { type: 'sortCondition', dxfId: 0 },
        });
    });
    const opaque =
        '<m:AlternateContent><m:Choice Requires="v"><v:value/></m:Choice></m:AlternateContent>';
    const colorColumn = {
        columnFilters: [{ dxf: undefined, filters: [{ colorFilter: { dxfId: 2 } }] }],
    };
    it.each([
        [
            column(`${color}<filter colId="1">${opaque}</filter>`),
            {
                columnFilters: [
                    { dxf: undefined, filters: [{ colorFilter: { dxfId: 2 } }, { colId: 1 }] },
                ],
            },
        ],
        [column(color + opaque), colorColumn],
        [
            rules(rule(`${dxf}<sortCondition ref="A2:A4"/>${opaque}`)),
            {
                sortRules: {
                    rules: [{ dxf: { font: { b: true } }, condition: { dxfId: undefined } }],
                },
            },
        ],
        [
            rules(rule(`<sortCondition ref="A2:A4" sortBy="cellColor" dxfId="0"/>${opaque}`)),
            { sortRules: { rules: [{ dxf: undefined, condition: { dxfId: 0 } }] } },
        ],
    ] as const)('替代分支与未配对的格式声明均可读取 %#', (body, expected) => {
        const part = read(view(filter(body)));
        expect(part?.namedSheetViews[0]?.nsvFilters[0]).toMatchObject(expected);
        expect(part?.xmlDocument().root.rawStr()).toContain(opaque);
        expect(part?.diagnostics).toEqual([]);
    });
    it('独立保留筛选格式和排序属性，不推导配对声明', () => {
        const sorts =
            rule('<sortCondition ref="A1" sortBy="value" dxfId="0"/>') +
            rule('<sortCondition ref="A1" sortBy="value" iconSet="3Stars"/>') +
            rule(dxf) +
            rule('<richSortCondition ref="A1" iconId="2"/>') +
            rule('<sortCondition ref="A1" sortBy="cellColor" dxfId="1"/>');
        const part = read(view(filter(column(color) + column(dxf) + rules(sorts))));
        const f = part?.namedSheetViews[0]?.nsvFilters[0];
        expect(f?.columnFilters).toMatchObject([
            { dxf: undefined, filters: [{ colorFilter: { dxfId: 2 } }] },
            { dxf: { font: { b: true } }, filters: [] },
        ]);
        expect(f?.sortRules?.rules).toMatchObject([
            { dxf: undefined, condition: { sortBy: 'value', dxfId: 0 } },
            { condition: { sortBy: 'value', iconSet: '3Stars' } },
            { dxf: { font: { b: true } }, condition: undefined },
            { condition: { sortBy: undefined, iconId: 2 } },
            { dxf: undefined, condition: { dxfId: 1 } },
        ]);
        expect(part?.diagnostics).toEqual([]);
        expect(() => read(view(filter(column('<dxf><other:font/></dxf>'))))).toThrowError(
            expect.objectContaining({ code: 'MALFORMED_XML' }),
        );
    });
    it('未知替代分支可能包含格式或条件，保留可见声明', () => {
        const alt =
            '<m:AlternateContent><m:Choice Requires="v"><v:value/></m:Choice></m:AlternateContent>';
        const result = read(view(filter(column(alt + color) + rules(rule(dxf + alt)))));
        const f = result?.namedSheetViews[0]?.nsvFilters[0];
        expect(f?.columnFilters[0]?.filters[0]?.colorFilter?.dxfId).toBe(2);
        expect(f?.sortRules?.rules[0]?.dxf?.extLst[0]?.uri).toBe('dxf');
        expect(result?.xmlDocument().root.rawStr()).toContain(alt);
    });
    it('未建模标量位置的替代分支可查原 XML', () => {
        const alt = '<m:AlternateContent><m:Fallback/></m:AlternateContent>';
        const r = read(view(alt));
        expect(r?.namedSheetViews[0]?.nsvFilters).toEqual([]);
        expect(r?.xmlDocument().root.rawStr()).toContain(alt);
    });
    it.each([
        view() + view('', 'Other'),
        view() + view('', name, guid),
        view('', 'V', 'bad'),
        view().replace('name=', 'other='),
        view('<nsvFilter/>'),
        view(filter().replace('tableId="0"', 'tableId="-1"')),
        view(filter(column().replace('colId', 'bad'))),
        view(filter(column().replace(guid, 'bad'))),
        ext + view(),
        view(ext + filter()),
        view(filter(ext + rules())),
        view(filter(rules() + column())),
        view(filter(column(color + dxf))),
        view(filter(column('<filter/>'))),
        view(filter(column('<filter colId="1"><filters/></filter>'))),
        view(filter(rules(rule().repeat(65)))),
        view(filter(rules().replace('<sortRules>', '<sortRules sortMethod="bad">'))),
        view(filter(rules(rule('<sortCondition/>')))),
        view(filter(rules(rule('<sortCondition ref="A1"/><richSortCondition ref="B2"/>')))),
        view(filter(rules(rule('<sortCondition ref="A1" sortBy="icon" iconSet="nonexistent"/>')))),
        view(filter(rules(rule('<sortCondition ref="A1"><bad/></sortCondition>')))),
        view(filter(column(ext + ext))),
        view(filter(column('<filter colId="1"><x:foo/></filter>'))),
        view(filter(rules() + rules())),
        view(
            filter(
                column()
                    .replace('columnFilter', 'x:columnFilter')
                    .replace('/columnFilter', '/x:columnFilter'),
            ),
        ),
    ])('结构、局部约束或词法损坏只在访问目标时报错 %#', (body) => {
        const parts = book(body).worksheetAt(0)?.parts;
        expect(() => parts?.namedSheetViews()).toThrowError(
            expect.objectContaining({ code: broken, path: '/n.xml' }),
        );
    });
    it('内联格式保留底层错误，排序引用沿用 INVALID_CELL_REF', () => {
        expect(() =>
            read(view(filter(column(`<dxf><x:font/><x:font/></dxf>${color}`)))),
        ).toThrowError(
            expect.objectContaining({
                code: broken,
                cause: expect.objectContaining({ code: 'INVALID_STYLES' }),
            }),
        );
        expect(() => read(view(filter(rules(rule('<sortCondition ref="bad"/>')))))).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF', path: '/n.xml' }),
        );
    });
});
