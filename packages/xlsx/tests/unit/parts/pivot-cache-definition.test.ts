import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OFFICE_REL_STRICT_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const rel = OFFICE_REL_STRICT_NS;
const ns = SPREADSHEET_STRICT_NS;
const source =
    '<cacheSource type="worksheet"><worksheetSource name="Sales_x0020_Data" rel:id="sheet"/></cacheSource>';
const fields = '<cacheFields count="1"><cacheField name="Region"/></cacheFields>';
const target = '<pivotCache cacheId="42" rel:id="def"/>';
const link = `<Relationship Id="def" Type="${rel}/pivotCacheDefinition" Target="../custom/cache.xml"/>`;

function workbook(xml: string, refs = target, links = link) {
    const relationships = (items: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`,
        );
    return openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
           <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
           <Default Extension="xml" ContentType="application/xml"/></Types>`),
            '_rels/.rels': relationships(
                `<Relationship Id="book" Type="${rel}/officeDocument" Target="xl/book.xml"/>`,
            ),
            'xl/book.xml': strToU8(
                `<workbook xmlns="${ns}" xmlns:rel="${rel}">${refs ? `<pivotCaches>${refs}</pivotCaches>` : ''}</workbook>`,
            ),
            'xl/_rels/book.xml.rels': relationships(links),
            'custom/cache.xml': strToU8(xml),
            'custom/other.xml': strToU8(definition(fields)),
            'custom/records.xml': strToU8('<malformed'),
            'custom/_rels/cache.xml.rels': relationships(
                `<Relationship Id="records" Type="${rel}/pivotCacheRecords" Target="records.xml"/>`,
            ),
        }),
    );
}

function definition(body = `${source}${fields}`, attrs = '') {
    return `<pivotCacheDefinition xmlns="${ns}" xmlns:rel="${rel}" ${attrs}>${body}</pivotCacheDefinition>`;
}

describe('按工作簿引用读取透视缓存定义', () => {
    it('支持非默认路径和 Strict，按路径复用，不读取记录', () => {
        const xml = definition(
            undefined,
            'rel:id="records" refreshedDateIso="2026-01-01T00:00:00Z" enableRefresh="0"',
        );
        const refs = `${target}<pivotCache cacheId="3" rel:id="another"/>`;
        const links = `${link}${link.replace('Id="def"', 'Id="another"')}`;
        const { parts } = workbook(xml, refs, links);
        const single = parts.pivotCacheDefinition(3);
        const result = parts.pivotCacheDefinitions();
        expect(single).toBe(result[1]);
        expect(parts.pivotCacheDefinition(42)).toBe(single);
        expect(result).toHaveLength(2);
        expect(result[0]).toBe(result[1]);
        expect(result[0]).toMatchObject({
            path: '/custom/cache.xml',
            rId: 'records',
            enableRefresh: false,
            refreshedDate: undefined,
            refreshedDateIso: '2026-01-01T00:00:00Z',
            cacheSource: {
                type: 'worksheet',
                worksheetSource: { name: 'Sales Data', ref: undefined, rId: 'sheet' },
            },
            cacheFields: { count: 1, fields: [{ name: 'Region', sharedItems: undefined }] },
        });
    });
    it('单取只解析命中的定义，批取失败后仍可单取有效定义', () => {
        const refs = `${target}<pivotCache cacheId="0" rel:id="broken"/>`;
        const links = `${link}${link.replace('Id="def"', 'Id="broken"').replace('cache.xml', 'other.xml')}`;
        const { parts } = workbook(definition(), refs, links);
        expect(parts.pivotCacheDefinition(1)).toBeUndefined();
        const first = parts.pivotCacheDefinition(42);
        expect(first?.path).toBe('/custom/cache.xml');
        const error = expect.objectContaining({
            code: 'INVALID_PIVOT_CACHE_DEFINITION',
            path: '/custom/other.xml',
        });
        expect(() => parts.pivotCacheDefinitions()).toThrowError(error);
        expect(() => parts.pivotCacheDefinition(0)).toThrowError(error);
        expect(parts.pivotCacheDefinition(42)).toBe(first);
    });
    it.each(['$A$1:$C$5', '$A1:C$5', 'a1:c5'])('保留工作表来源的引用原文 %s', (ref) => {
        const xml = definition(
            `<cacheSource type="worksheet"><worksheetSource sheet="Sales" ref="${ref}"/></cacheSource>${fields}`,
        );
        const [cache] = workbook(xml).parts.pivotCacheDefinitions();
        expect(cache?.cacheSource.worksheetSource?.ref).toBe(ref);
    });
    it('声明指向不存在的 Part 时保留解析后的目标路径', () => {
        const { parts } = workbook(definition(), target, link.replace('cache.xml', 'absent.xml'));
        expect(() => parts.pivotCacheDefinitions()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/absent.xml',
            }),
        );
    });
    it('没有声明时不按文件名或关系猜测缓存', () => {
        const { parts } = workbook('<broken', '');
        expect(parts.pivotCacheDefinition(42)).toBeUndefined();
        expect(parts.pivotCacheDefinitions()).toEqual([]);
        expect(parts.pivotCacheDefinitions()).toBe(parts.pivotCacheDefinitions());
    });
    it('来源和定义各自保留未知扩展，未建模的区块可从 XML Tree 读取', () => {
        const xml =
            definition(`<cacheSource type="external"><extLst><ext uri="source"/></extLst></cacheSource>
            <cacheFields/><cacheHierarchies count="0"/><dimensions count="0"/>
            <extLst><ext uri="root"/></extLst>`);
        const def = workbook(xml).parts.pivotCacheDefinition(42);
        expect(def?.cacheSource.extLst).toMatchObject([{ type: 'unknown', uri: 'source' }]);
        expect(def?.cacheFields).toEqual({ count: undefined, fields: [] });
        expect(def?.extLst).toMatchObject([{ type: 'unknown', uri: 'root' }]);
        expect(def?.xmlDocument().findFirst('dimensions')).toBeDefined();
    });
    it('tpls 内只解析 SpreadsheetML 的 tpl，忽略外部命名空间的同名项', () => {
        const xml = definition(`${source}<cacheFields><cacheField name="F">
            <sharedItems><s v="a"><tpls xmlns:other="urn:other">
                <other:tpl item="9"/><tpl item="1"/>
            </tpls></s></sharedItems>
        </cacheField></cacheFields>`);
        const def = workbook(xml).parts.pivotCacheDefinition(42);
        expect(def?.cacheFields.fields[0]?.sharedItems?.items).toMatchObject([
            { type: 's', tpls: [{ tpl: [{ item: 1 }] }] },
        ]);
    });
    it('区分声明计数和数组长度，保留映射、元组、格式与空字符串', () => {
        const { parts } = workbook(
            definition(`<cacheSource type="external" connectionId="0"/>
           <cacheFields count="2"><cacheField name="F" serverField="1" hierarchy="-1" caption="A_x0020_B">
              <sharedItems count="3"><s v="" b="1" bc="FF335577" c="x" cp="1">
                <tpls c="1"><tpl fld="0" item="3"/></tpls><x v="-1"/>
              </s><b v="0"/></sharedItems>
              <mpMap/><mpMap v="0"/><extLst><ext uri="extra"/></extLst>
           </cacheField></cacheFields>`),
        );
        const [def] = parts.pivotCacheDefinitions();
        expect(def?.cacheSource).toMatchObject({
            type: 'external',
            connectionId: 0,
            worksheetSource: undefined,
        });
        expect(def?.cacheFields).toMatchObject({
            count: 2,
            fields: [
                {
                    hierarchy: -1,
                    serverField: true,
                    caption: 'A B',
                    mpMap: [{ v: undefined }, { v: 0 }],
                    extLst: [{ type: 'unknown', uri: 'extra' }],
                    sharedItems: {
                        count: 3,
                        items: [
                            {
                                type: 's',
                                v: '',
                                b: true,
                                bc: 'FF335577',
                                c: 'x',
                                cp: 1,
                                tpls: [{ c: 1, tpl: [{ fld: 0, item: 3 }] }],
                                x: [{ v: -1 }],
                            },
                            { type: 'b', v: false },
                        ],
                    },
                },
            ],
        });
    });
    it.each([
        '',
        link.replace('pivotCacheDefinition', 'pivotCacheRecords'),
        link.replace(
            'Target="../custom/cache.xml"',
            'Target="https://example.org/cache.xml" TargetMode="External"',
        ),
    ])('访问时才拒绝错误的定义关系 %#', (links) => {
        const { parts } = workbook(definition(), target, links);
        expect(parts.workbook.pivotCaches).toHaveLength(1);
        expect(() => parts.pivotCacheDefinitions()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/xl/book.xml',
            }),
        );
    });
    it.each([
        '<wrong/>',
        definition(`${source}<cacheFields count="-1"/>`),
        definition(
            `${source}<cacheFields><cacheField name="x"><sharedItems/><sharedItems/></cacheField></cacheFields>`,
        ),
        definition(
            `${source}<cacheFields><cacheField name="x"><mpMap/><sharedItems/></cacheField></cacheFields>`,
        ),
        definition(
            `${source}<cacheFields><cacheField name="x"><sharedItems maxValue="bad"/></cacheField></cacheFields>`,
        ),
        definition(
            `<cacheSource type="worksheet"><worksheetSource ref="A$$1"/></cacheSource>${fields}`,
        ),
        definition(
            `<cacheSource type="worksheet"><worksheetSource><name/></worksheetSource></cacheSource>${fields}`,
        ),
        definition(
            `${source}<cacheFields><cacheField name="x"><mpMap><x/></mpMap></cacheField></cacheFields>`,
        ),
        definition(''),
        definition(source),
        definition(fields),
        definition(`${fields}${source}`),
        definition(`${source}${source}${fields}`),
        definition(`${source}${fields}${fields}`),
        definition(`${source}${fields}<kpis/><cacheHierarchies/>`),
        definition(`${source}${fields}<maps/><maps/>`),
        definition(`${source}${fields}<extLst/><dimensions/>`),
        definition(`${source}${fields}<cacheField/>`),
        definition(undefined, 'createdVersion="256"'),
        definition(undefined, 'refreshedDate="45500"'),
        definition(undefined, 'refreshedDateIso="not-a-date"'),
        definition(undefined, 'saveData="yes"'),
        definition(undefined, 'recordCount="-1"'),
        definition(undefined, 'rel:id=""'),
        definition(`<cacheSource type="other"/>${fields}`),
        definition(
            `<cacheSource type="worksheet"><worksheetSource ref="A0"/></cacheSource>${fields}`,
        ),
        definition(
            `<cacheSource type="worksheet"><worksheetSource/><worksheetSource/></cacheSource>${fields}`,
        ),
        definition(`${source}<cacheFields><cacheField/></cacheFields>`),
        ...[
            '<s v=""><x><x/></x></s>',
            '<s v=""><tpls><tpl item="1"><x/></tpl></tpls></s>',
            '<s/>',
            '<n v="NaN"/>',
            '<b v="2"/>',
            '<d v="2025-13-01T00:00:00"/>',
            '<x v="1"/>',
            '<e/>',
            '<m v="0"/>',
            '<e v="#N/A"><tpls><tpl item="0"/></tpls><tpls><tpl item="1"/></tpls></e>',
            '<s v="a"><tpls/></s>',
            '<s v="a"><tpls><other:tpl xmlns:other="urn:other" item="1"/></tpls></s>',
            '<s v="a"><tpls><tpl item="1"/><x/></tpls></s>',
            '<n v="0"><tpls><tpl/></tpls></n>',
        ].map((item) =>
            definition(
                `${source}<cacheFields><cacheField name="x"><sharedItems>${item}</sharedItems></cacheField></cacheFields>`,
            ),
        ),
    ])('定义结构和属性错误在按需加载时报告目标路径，失败后重试 %#', (xml) => {
        const { parts } = workbook(xml);
        for (let i = 0; i < 2; i++) {
            expect(() => parts.pivotCacheDefinitions()).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_PIVOT_CACHE_DEFINITION',
                    path: '/custom/cache.xml',
                }),
            );
        }
    });
});

it('透视缓存扩展保留显式布尔值，拒绝非法属性', () => {
    const parse = (attrs: string) =>
        workbook(
            definition(
                `${source}${fields}<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}"><pivotCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ${attrs}/></ext></extLst>`,
            ),
        ).parts.pivotCacheDefinitions()[0]?.extLst[0];
    expect(parse('slicerData="0" supportAddCalcMems="true"')).toMatchObject({
        slicerData: false,
        supportAddCalcMems: true,
        pivotCacheId: undefined,
    });
    for (const attrs of ['pivotCacheId="-1"', 'slicerData="2"'])
        expect(() => parse(attrs)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION' }),
        );
});

it('透视缓存扩展保留零 ID 和可选标记，区分缺失与显式 false', () => {
    const xml = definition(
        `${source}${fields}<extLst><ext uri="{725AE2AE-9491-48BE-B2B4-4EB974FC3084}"><pivotCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" pivotCacheId="0" supportSubqueryCalcMem="1" supportSubqueryNonVisual="false"/></ext></extLst>`,
    );
    expect(workbook(xml).parts.pivotCacheDefinition(42)?.extLst[0]).toStrictEqual({
        type: 'pivotCacheDefinition',
        uri: '{725AE2AE-9491-48BE-B2B4-4EB974FC3084}',
        pivotCacheId: 0,
        supportSubqueryNonVisual: false,
        supportSubqueryCalcMem: true,
        slicerData: undefined,
        supportAddCalcMems: undefined,
    });
});

it.each([
    '',
    '<pivotCacheDefinition/>',
    '<x:pivotCacheDefinition><x:bad/></x:pivotCacheDefinition>',
    '<x:pivotCacheDefinition/><x:pivotCacheDefinition/>',
])('透视缓存扩展只接受单个 x14 声明 %s', (payload) => {
    const wb = workbook(
        definition(
            `${source}${fields}<extLst><ext uri="{725AE2AE-9491-48BE-B2B4-4EB974FC3084}" xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">${payload}</ext></extLst>`,
        ),
    );
    expect(() => wb.parts.pivotCacheDefinition(42)).toThrowError(
        expect.objectContaining({
            code: 'INVALID_PIVOT_CACHE_DEFINITION',
            path: '/custom/cache.xml',
        }),
    );
});

describe('透视缓存的 dataSourceClean 扩展', () => {
    const uri = '{F4336242-56EE-4DD3-A5F7-E900642BF6E9}';
    const cleanNs = 'http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean';
    function partsFor(body: string) {
        return workbook(
            definition(`${source}${fields}<extLst xmlns:p="${cleanNs}">${body}</extLst>`),
        ).parts;
    }

    it('长空白只允许在真值两端出现', () => {
        const blank = ' '.repeat(32000);
        const read = (text: string) =>
            partsFor(
                `<ext uri="${uri}"><p:dataSourceClean>${text}</p:dataSourceClean></ext>`,
            ).pivotCacheDefinition(42);
        expect(read(`${blank}true${blank}`)?.extLst[0]).toMatchObject({
            type: 'dataSourceClean',
            value: true,
        });
        expect(() => read(`1${blank}1`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION' }),
        );
    });

    it('Strict 中只解析已知 URI，保留顺序、URI 大小写及未知节点', () => {
        const lower = uri.toLowerCase();
        const unknown = '<ext uri="other"><p:dataSourceClean>0</p:dataSourceClean></ext>';
        const parts = partsFor(`
            ${unknown}
            <ext uri=" ${lower} "><p:dataSourceClean>&#x9;true </p:dataSourceClean></ext>
            <ext><p:dataSourceClean/></ext>
            <ext uri="${uri}"><p:dataSourceClean><![CDATA[1]]></p:dataSourceClean></ext>`);
        const ext = parts.pivotCacheDefinition(42)?.extLst;
        expect(ext?.map((item) => item.type)).toEqual([
            'unknown',
            'dataSourceClean',
            'unknown',
            'dataSourceClean',
        ]);
        if (ext?.[0]?.type !== 'unknown') expect.unreachable();
        expect(ext[0].node.rawStr()).toBe(unknown);
        expect(ext[0].node.child('dataSourceClean', cleanNs)?.text()).toBe('0');
        expect(ext[1]).toStrictEqual({ type: 'dataSourceClean', uri: lower, value: true });
        expect(ext[3]).toStrictEqual({ type: 'dataSourceClean', uri, value: true });
    });

    it.each([
        '',
        '<dataSourceClean>1</dataSourceClean>',
        '<p:other>1</p:other>',
        '<p:dataSourceClean/>',
        '<p:dataSourceClean>1</p:dataSourceClean>'.repeat(2),
        ...['0', 'false', 'TRUE', '2', ' ', '\u00a01', '<p:child>1</p:child>', '1<p:child/>'].map(
            (text) => `<p:dataSourceClean>${text}</p:dataSourceClean>`,
        ),
    ])('在加载对应缓存定义时拒绝非法声明 %#', (body) => {
        const parts = partsFor(`<ext uri="${uri}">${body}</ext>`);
        expect(parts.pivotCacheDefinition(999)).toBeUndefined();
        expect(() => parts.pivotCacheDefinition(42)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/cache.xml',
            }),
        );
    });
});
