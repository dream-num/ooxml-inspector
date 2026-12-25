import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
    X15,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const refs = '<t:timelineCacheRefs><t:timelineCacheRef r:id="c"/></t:timelineCacheRefs>';
const views = '<t:timelineRefs><t:timelineRef r:id="v"/></t:timelineRefs>';
const ext = '<extLst><x:ext uri="u"><v xmlns="urn:vendor"/></x:ext></extLst>';
const attrs = 'name="Date_x0020_Field" cache="N" level="2" selectionLevel="3"';
const dates = 'startDate="2024-02-29T00:00:00" endDate="2024-03-01T01:02:03.45+01:00"';
const bounds = `<bounds ${dates}/>`;
const state = (body = bounds, filter = 'dateBetween') =>
    `<state minimalRefreshVersion="6" lastRefreshVersion="7" pivotCacheId="2108607947" filterType="${filter}">${body}</state>`;
const uid = 'xr:uid="{860E746B-D4D3-44AF-94EA-2E613DB0A286}"';
const relBase = 'http://schemas.microsoft.com/office/';
const normal = ['2011/relationships/timelineCache', '2011/relationships/timeline'];
const standard = ['2010/relationships/TimelineCache', '2010/relationships/Timeline'];
function book({
    strict = false,
    types = normal,
    cache = state(),
    view = `<timeline ${attrs}/>`,
    bookRefs = refs,
    sheetRefs = views,
    external = false,
    target = 'v.xml',
    extra = '',
    rootCaches = '',
    cacheAttrs = 'name="N" sourceName="D"',
} = {}) {
    const x = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const r = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const ns = `xmlns="${x}" xmlns:r="${r}" xmlns:t="${X15}"`;
    const t = `xmlns="${X15}" xmlns:x="${x}" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10"`;
    const link = (id: string, type: string, path: string) =>
        `<Relationship Id="${id}" Type="${type}" Target="${path}" ${external && ['v', 'c'].includes(id) ? 'TargetMode="External"' : ''}/>`;
    const links = (xml: string) =>
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${xml}</Relationships>`;
    const files = {
        '[Content_Types].xml':
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
        '_rels/.rels': links(link('b', `${r}/officeDocument`, 'b.xml')),
        '_rels/b.xml.rels': links(
            link('s', `${r}/worksheet`, 's.xml') +
                link('c', relBase + types[0], 'c.xml') +
                link('a', relBase + types[0], 'a.xml'),
        ),
        '_rels/s.xml.rels': links(
            link('v', relBase + types[1], target) + link('a', relBase + types[1], 'a-view.xml'),
        ),
        'b.xml': `<workbook ${ns}><sheets><sheet name="A" sheetId="1" r:id="s"/></sheets>${rootCaches}<extLst>${bookRefs === '-' ? '' : `<ext uri="{d0ca8ca8-9f24-4464-bf8e-62219dcf47f9}">${bookRefs}</ext>`}${extra}<ext uri="other">${refs}</ext></extLst></workbook>`,
        's.xml': `<worksheet ${ns}><sheetData/><extLst>${sheetRefs === '-' ? '' : `<ext uri="{7E03D99C-DC04-49D9-9315-930204A7B6E9}">${sheetRefs}</ext>`}</extLst></worksheet>`,
        'a.xml': `<timelineCacheDefinition ${t} name="A" sourceName="D">${state()}</timelineCacheDefinition>`,
        'c.xml': `<timelineCacheDefinition ${t} ${cacheAttrs}>${cache}</timelineCacheDefinition>`,
        'a-view.xml': `<timelines ${t}><timeline name="A" cache="A" level="1" selectionLevel="2"/></timelines>`,
        'v.xml': `<timelines ${t}>${view}</timelines>`,
    };
    return openWorkbook(
        zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)]))),
    );
}

describe('时间线引用与懒加载', () => {
    it('两个入口均按宿主引用顺序加载不同目标，并复用首尾目标', () => {
        const wb = book({
            bookRefs: refs.replace(
                '/>',
                '/><t:timelineCacheRef r:id="a"/><t:timelineCacheRef r:id="c"/>',
            ),
            sheetRefs: views.replace('/>', '/><t:timelineRef r:id="a"/><t:timelineRef r:id="v"/>'),
        });
        const caches = wb.parts.timelineCaches();
        const timelines = wb.worksheetAt(0)?.parts.timelines();
        expect(caches.map((c) => c.name)).toEqual(['N', 'A', 'N']);
        expect(caches[0]).toBe(caches[2]);
        expect(timelines?.map((t) => t.timelines[0]?.name)).toEqual([
            'Date Field',
            'A',
            'Date Field',
        ]);
        expect(timelines?.[0]).toBe(timelines?.[2]);
    });
    const pivotRefs = (xml: string) =>
        `<ext uri="{A2CB5862-8E78-49C6-8D9D-AF26E26ADB89}"><t:timelineCachePivotCaches>${xml}</t:timelineCachePivotCaches></ext>`;
    const pivot = '<pivotCache cacheId="3" r:id="p"/>';
    it.each(['', pivot + pivot, '<pivotCache cacheId="3"/>', '<pivotCache cacheId="3" r:id=" "/>'])(
        '打开时拒绝不完整或重复的时间线透视缓存引用 %#',
        (xml) => {
            expect(() => book({ extra: pivotRefs(xml) })).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKBOOK' }),
            );
        },
    );
    it('根级和时间线扩展各自检查透视缓存标识', () => {
        const wb = book({
            extra: pivotRefs(pivot),
            rootCaches: `<pivotCaches>${pivot}</pivotCaches>`,
        });
        expect(wb.parts.workbook.pivotCaches).toEqual([{ cacheId: 3, rId: 'p' }]);
        expect(wb.parts.workbook.extLst[1]).toMatchObject({
            type: 'timelineCachePivotCaches',
            pivotCaches: [{ cacheId: 3, rId: 'p' }],
        });
    });
    it.each([false, true])('两组关系类型可读，按声明顺序保留重复，Strict=%s', (strict) => {
        const wb = book({
            strict,
            types: strict ? standard : normal,
            bookRefs: refs.replace('/>', '/><t:timelineCacheRef r:id="c"/>'),
            sheetRefs: views.replace('/>', '/><t:timelineRef r:id="v"/>'),
            extra: '<ext uri="{A2CB5862-8E78-49c6-8D9D-AF26E26ADB89}"><t:timelineCachePivotCaches><pivotCache cacheId="2" r:id="other"/></t:timelineCachePivotCaches></ext>',
        });
        expect(wb.parts.workbook.pivotCaches).toEqual([]);
        expect(wb.parts.workbook.extLst).toMatchObject([
            { type: 'timelineCacheRefs', timelineCacheRefs: [{ rId: 'c' }, { rId: 'c' }] },
            { type: 'timelineCachePivotCaches', pivotCaches: [{ cacheId: 2, rId: 'other' }] },
            { type: 'unknown' },
        ]);
        const ws = wb.worksheetAt(0)?.parts;
        expect(ws?.worksheet.extLst).toMatchObject([
            { type: 'timelineRefs', timelineRefs: [{ rId: 'v' }, { rId: 'v' }] },
        ]);
        const c = wb.parts.timelineCaches();
        expect(c).toHaveLength(2);
        expect(c[0]).toBe(c[1]);
        expect(c).toBe(wb.parts.timelineCaches());
        expect(c[0]?.xmlDocument().root.name).toBe('timelineCacheDefinition');
        expect(c[0]).toMatchObject({
            name: 'N',
            sourceName: 'D',
            pivotTables: [],
            state: {
                pivotCacheId: 2108607947,
                selection: undefined,
                singleRangeFilterState: undefined,
                bounds: { endDate: '2024-03-01T01:02:03.45+01:00' },
            },
        });
        const v = ws?.timelines();
        expect(v).toHaveLength(2);
        expect(v?.[0]).toBe(v?.[1]);
        expect(v).toBe(ws?.timelines());
        expect(v?.[0]?.timelines[0]).toMatchObject({
            name: 'Date Field',
            cache: 'N',
            level: 2,
            selectionLevel: 3,
            showHeader: undefined,
            uid: undefined,
            extLst: [],
        });
    });
    it('没有引用时忽略同名未知扩展和孤立关系', () => {
        const wb = book({ bookRefs: '-', sheetRefs: '-' });
        expect(wb.parts.timelineCaches()).toEqual([]);
        expect(wb.worksheetAt(0)?.parts.timelines()).toEqual([]);
    });
    it.each([
        { external: true },
        { types: normal.map((t) => t.toUpperCase()) },
        { types: [...normal].reverse() },
        {
            sheetRefs: views.replace('"v"', '"missing"'),
            bookRefs: refs.replace('"c"', '"missing"'),
        },
    ])('访问时拒绝外部、错类型或缺失的关系 %#', (options) => {
        const wb = book(options);
        const ws = wb.worksheetAt(0);
        expect(() => wb.parts.timelineCaches()).toThrowError(
            expect.objectContaining({ code: 'INVALID_TIMELINE_CACHE', path: '/b.xml' }),
        );
        expect(() => ws?.parts.timelines()).toThrowError(
            expect.objectContaining({ code: 'INVALID_TIMELINES', path: '/s.xml' }),
        );
    });
    it('目标缺失时保留目标路径，缓存仍可独立读取', () => {
        const wb = book({ target: 'missing.xml' });
        expect(() => wb.worksheetAt(0)?.parts.timelines()).toThrowError(
            expect.objectContaining({ code: 'INVALID_TIMELINES', path: '/missing.xml' }),
        );
        expect(wb.parts.timelineCaches()).toHaveLength(1);
    });
    it.each([
        '',
        refs + refs,
        refs.replace('r:id', 'id'),
        '<t:timelineCacheRefs/>',
        refs.replace('t:timelineCacheRef ', 'timelineCacheRef '),
    ])('打开时拒绝工作簿扩展错误 %#', (bookRefs) => {
        expect(() => book({ bookRefs })).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKBOOK' }),
        );
    });
    it.each([
        '',
        views + views,
        views.replace('r:id', 'id'),
        '<t:timelineRefs/>',
        views.replace('/>', '><t:bad/></t:timelineRef>'),
    ])('读取工作表时拒绝视图引用错误 %#', (sheetRefs) => {
        const wb = book({ sheetRefs });
        expect(() => wb.worksheetAt(0)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
});

describe('时间线声明', () => {
    it('保留选择、范围、透视表顺序、整日标志、内嵌筛选和扩展', () => {
        const tables =
            '<pivotTables><pivotTable tabId="5" name="Q"/><pivotTable tabId="3" name="P_x0020_1"/></pivotTables>';
        const selection = `<selection ${dates}/>`;
        const filter =
            '<timelinePivotFilter fld="0" id="3" useWholeDay="0" name="K" description="Test"><autoFilter ref="$A$1:$A$3"><x:filterColumn colId="0"><x:filters><x:filter val="2024"/></x:filters></x:filterColumn></autoFilter></timelinePivotFilter>';
        const wb = book({
            cacheAttrs: `name="N" sourceName="D" ${uid}`,
            cache:
                tables +
                state(selection + bounds + ext, 'today').replace(
                    '<state ',
                    '<state singleRangeFilterState="false" ',
                ) +
                filter +
                ext,
        });
        const cache = wb.parts.timelineCaches()[0];
        expect(cache).toMatchObject({
            uid: uid.slice(8, -1),
            pivotTables: [
                { tabId: 5, name: 'Q' },
                { tabId: 3, name: 'P 1' },
            ],
            state: {
                singleRangeFilterState: false,
                filterType: 'today',
                minimalRefreshVersion: 6,
                lastRefreshVersion: 7,
                selection: { startDate: '2024-02-29T00:00:00' },
                extLst: [{ uri: 'u' }],
            },
            timelinePivotFilter: {
                fld: 0,
                id: 3,
                useWholeDay: false,
                name: 'K',
                description: 'Test',
                autoFilter: {
                    ref: '$A$1:$A$3',
                    filterColumns: [
                        { colId: 0, filters: { filters: [{ type: 'filter', val: '2024' }] } },
                    ],
                },
            },
            extLst: [{ type: 'unknown', uri: 'u' }],
        });
        expect(cache?.diagnostics).toMatchObject([{ code: 'INVALID_VALUE', path: '/c.xml' }]);
        expect(wb.diagnostics()).toEqual(cache?.diagnostics);
    });
    it('级别保留无符号整数，区分显示和选择。未知分支仍可通过 XML 查看', () => {
        const alt =
            '<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Fallback/></m:AlternateContent>';
        const view = `<timeline ${attrs.replace('level="2"', 'level="4294967295"')} ${uid} showSelectionLabel="false" showHeader="1" showHorizontalScrollbar="true" showTimeLevel="0" caption="D_x0020_A" style="Style" scrollPosition="2024-05-01T00:00:00Z">${alt}${ext}</timeline>`;
        const p = book({ view }).worksheetAt(0)?.parts.timelines()[0];
        expect(p?.timelines[0]).toMatchObject({
            name: 'Date Field',
            uid: uid.slice(8, -1),
            level: 4294967295,
            selectionLevel: 3,
            showHeader: true,
            showSelectionLabel: false,
            showHorizontalScrollbar: true,
            showTimeLevel: false,
            caption: 'D A',
            style: 'Style',
            scrollPosition: '2024-05-01T00:00:00Z',
            extLst: [{ type: 'unknown' }],
        });
        expect(p?.xmlDocument().root.rawStr()).toContain(alt);
    });
    it.each([
        ['<autoFilter><x:filterColumn/></autoFilter>', 'INVALID_TIMELINE_CACHE'],
        ['<autoFilter ref="bad"/>', 'INVALID_CELL_REF'],
    ])('传递内嵌筛选错误和缓存路径 %#', (body, code) => {
        const wb = book({
            cache: `${state(bounds, 'today')}<timelinePivotFilter fld="0" id="1">${body}</timelinePivotFilter>`,
        });
        expect(() => wb.parts.timelineCaches()).toThrowError(
            expect.objectContaining({ code, path: '/c.xml' }),
        );
    });
    const filter = '<timelinePivotFilter fld="1" id="2"/>';
    it.each(['dateBetween', 'dateEqual', 'unknown'])('独立保留 %s 状态与筛选声明', (filterType) => {
        const wb = book({ cache: state(bounds, filterType) + filter });
        expect(wb.parts.timelineCaches()[0]).toMatchObject({
            state: { filterType },
            timelinePivotFilter: { fld: 1, id: 2 },
            diagnostics: [],
        });
    });
    it.each([
        '',
        state() + state(),
        state(''),
        state(bounds + bounds),
        state(`${bounds}<selection/>`),
        state(ext + bounds),
        state(bounds, 'bad'),
        state().replace('2108607947', '-1'),
        state().replace('2024-02', '2023-02'),
        state().replace('2024-02', '02024-02'),
        state().replace('2024-02-29', '2024-04-31'),
        state().replace('00:00:00', '24:00:00.0001'),
        state().replace('startDate', 'other'),
        state().replace('lastRefreshVersion', 'other'),
        state().replace('<bounds', '<x:bounds'),
        state(bounds, 'today') + filter + filter,
        filter + state(),
        `<pivotTables/>${state()}`,
        `<pivotTables><pivotTable tabId="05" name="A"/><pivotTable tabId="5" name="_x0041_"/></pivotTables>${state()}`,
        `${state()}<pivotTables/>`,
        state(bounds, 'today') + filter.replace('fld', 'other'),
        state(bounds, 'today') + filter.replace('/>', '><x:autoFilter/></timelinePivotFilter>'),
        state() + ext + ext,
    ])('按需拒绝缓存结构或词法错误 %#', (cache) => {
        const wb = book({ cache });
        expect(wb.worksheetAt(0)?.parts.timelines()).toHaveLength(1);
        expect(() => wb.parts.timelineCaches()).toThrowError(
            expect.objectContaining({ code: 'INVALID_TIMELINE_CACHE', path: '/c.xml' }),
        );
    });
    it('按 XSD 保留显式空的名称与标题，不补默认值', () => {
        const view = '<timeline name="" caption="" cache="N" level="0" selectionLevel="0"/>';
        expect(book({ view }).worksheetAt(0)?.parts.timelines()[0]?.timelines[0]).toMatchObject({
            name: '',
            caption: '',
            level: 0,
            selectionLevel: 0,
        });
    });
    const good = `<timeline ${attrs} ${uid}/>`;
    it.each([
        '',
        good + good.replace('Date', 'Day'),
        `${good}<timeline ${attrs.replace('Date', 'Day')}/>`,
        good.replace('xr:uid="', 'xr:uid="bad'),
        good.replace('cache=', 'other='),
        good.replace('selectionLevel', 'other'),
        good.replace('level="2"', 'level="2.5"'),
        good.replace('level="2"', 'level="&#160;2"'),
        good.replace('/>', ' showTimeLevel="on"/>'),
        good.replace('/>', ' scrollPosition="2024-03-01"/>'),
        good.replace('/>', `>${ext}${ext}</timeline>`),
        good.replace('<timeline', '<x:timeline'),
    ])('按需拒绝视图结构或词法错误 %#', (view) => {
        const wb = book({ view });
        expect(wb.parts.timelineCaches()).toHaveLength(1);
        expect(() => wb.worksheetAt(0)?.parts.timelines()).toThrowError(
            expect.objectContaining({ code: 'INVALID_TIMELINES', path: '/v.xml' }),
        );
    });
});
