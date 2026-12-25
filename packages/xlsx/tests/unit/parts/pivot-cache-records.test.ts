import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    SPREADSHEET_STRICT_NS as ns,
    OFFICE_REL_STRICT_NS as rel,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const relationship = `<Relationship Id="rows" Type="${rel}/pivotCacheRecords" Target="data/rows.xml"/>`;
const records = (body: string, attrs = '') =>
    `<pivotCacheRecords xmlns="${ns}" ${attrs}>${body}</pivotCacheRecords>`;

function workbook(xml: string, links = relationship, id = 'rel:id="rows"', extra = '') {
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
                `<Relationship Id="book" Type="${rel}/officeDocument" Target="book.xml"/>`,
            ),
            'book.xml': strToU8(`<workbook xmlns="${ns}" xmlns:rel="${rel}"><pivotCaches>
            <pivotCache cacheId="0" rel:id="def"/>${extra}</pivotCaches></workbook>`),
            '_rels/book.xml.rels': relationships(
                `<Relationship Id="def" Type="${rel}/pivotCacheDefinition" Target="custom/cache.xml"/>`,
            ),
            'custom/cache.xml':
                strToU8(`<pivotCacheDefinition xmlns="${ns}" xmlns:rel="${rel}" ${id} recordCount="7">
            <cacheSource type="worksheet"/><cacheFields count="1"><cacheField name="A"/></cacheFields>
            </pivotCacheDefinition>`),
            'custom/_rels/cache.xml.rels': relationships(links),
            'custom/data/rows.xml': strToU8(xml),
        }),
    ).parts;
}

describe('透视缓存记录', () => {
    it('缓存记录与元组缓存的数值、索引和字段组合规则互不影响', () => {
        const read = (body: string) => workbook(records(`<r>${body}</r>`)).pivotCacheRecords(0);
        for (const xml of ['<n v="INF"/>', '<m><tpls><tpl item="-0"/></tpls></m>'])
            expect(() => read(xml)).toThrowError(
                expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_RECORDS' }),
            );
        expect(
            read('<m><tpls><tpl item="0" fld="1" hier="2"/></tpls></m>')?.records[0],
        ).toMatchObject({ items: [{ tpls: [{ tpl: [{ item: 0, fld: 1, hier: 2 }] }] }] });
    });
    it('按声明的 cacheId 和定义关系取记录，保留顺序、显式计数和扩展', () => {
        const parts = workbook(
            records(
                `<r><x v="0"/><s v="A_x0020_B"/><m/><n v="-2.5E1"/>
            <b v="false"/><e v="#N/A"/><d v="2024-02-29T01:02:03Z"/></r>
            <extLst><ext uri="test"><other xmlns="urn:other"/></ext></extLst>`,
                'count="9"',
            ),
        );
        const part = parts.pivotCacheRecords(0);
        expect(part?.path).toBe('/custom/data/rows.xml');
        expect(part?.count).toBe(9);
        expect(part?.records).toMatchObject([
            {
                items: [
                    { type: 'x', v: 0 },
                    { type: 's', v: 'A B' },
                    { type: 'm' },
                    { type: 'n', v: -25 },
                    { type: 'b', v: false },
                    { type: 'e', v: '#N/A' },
                    { type: 'd', v: '2024-02-29T01:02:03Z' },
                ],
            },
        ]);
        expect(part?.records[0]?.items[2]).not.toHaveProperty('v');
        expect(part?.extLst[0]?.uri).toBe('test');
        expect(part?.xmlDocument().root.name).toBe('pivotCacheRecords');
        expect(part?.xmlDocument()).toBe(part?.xmlDocument());
        expect(parts.pivotCacheRecords(0)).toBe(part);
        expect(parts.pivotCacheDefinitions()[0]?.recordCount).toBe(7);
        expect(parts.pivotCacheRecords(7)).toBeUndefined();
    });
    it('区分记录索引与值下的成员属性索引，保留元组和格式', () => {
        const parts = workbook(
            records(`<r><x v="4294967295"/><s v="" u="1" c="X" bc="00FF00FF" in="3" cp="2">
            <tpls c="1"><tpl fld="2" item="7"/></tpls><x/><x v="-1"/></s></r>`),
        );
        expect(parts.pivotCacheRecords(0)?.records[0]?.items).toMatchObject([
            { type: 'x', v: 4294967295 },
            {
                type: 's',
                v: '',
                u: true,
                c: 'X',
                bc: '00FF00FF',
                in: 3,
                cp: 2,
                tpls: [{ c: 1, tpl: [{ fld: 2, item: 7 }] }],
                x: [{ v: undefined }, { v: -1 }],
            },
        ]);
    });
    it('没有 r:id 时即使存在同类型关系也不读取记录', () => {
        const parts = workbook('<broken', relationship, '');
        expect(parts.pivotCacheRecords(0)).toBeUndefined();
    });
    it('只读取指定缓存，不因其他损坏的定义而失败', () => {
        const parts = workbook(
            records(''),
            relationship,
            undefined,
            '<pivotCache cacheId="25" rel:id="missing"/>',
        );
        expect(parts.pivotCacheRecords(0)).toMatchObject({ count: undefined, records: [] });
        expect(() => parts.pivotCacheRecords(25)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION' }),
        );
    });
    it('不同缓存 ID 解析到同一路径时复用记录 Part', () => {
        const parts = workbook(
            records('<r><n v="1"/></r><r><n v="2"/></r>', 'count="5"'),
            relationship,
            undefined,
            '<pivotCache cacheId="3" rel:id="def"/>',
        );
        const part = parts.pivotCacheRecords(3);
        expect(part?.records).toHaveLength(2);
        expect(parts.pivotCacheRecords(0)).toBe(part);
    });
    it.each([
        '',
        relationship.replace('pivotCacheRecords', 'pivotCacheDefinition'),
        relationship.replace('data/rows.xml', 'missing.xml'),
        relationship.replace(
            'Target="data/rows.xml"',
            'TargetMode="External" Target="https://example.org/rows"',
        ),
    ])('拒绝失效的显式关系 %s', (links) => {
        const parts = workbook(records(''), links);
        expect(() => parts.pivotCacheRecords(0)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_RECORDS' }),
        );
    });
    it.each([
        '<other/>',
        records('', 'count="-1"'),
        records('<r/>'),
        records('<other/>'),
        records('<extLst/><extLst/>'),
        records('<extLst/><r><m/></r>'),
        records('<extLst><r/></extLst>'),
        ...[
            '<x/>',
            '<x v="-1"/>',
            '<x v="4294967296"/>',
            '<x v="1"><x/></x>',
            '<other/>',
            '<s/>',
            '<n v="1,5"/>',
            '<e/>',
            '<d v="2024-13-30T00:00:00"/>',
            '<d v="2024-12-30T24:01:00"/>',
            '<d v="2024-01-01"/>',
            '<s v="ok"><tpls><tpl item="0"><x/></tpl></tpls></s>',
            '<m v="1"/>',
            '<m><x><x/></x></m>',
            '<b v="TRUE"/>',
            '<n v="1" fc="FFF"/>',
            '<m cp="-1"/>',
            '<m><tpls/></m>',
            '<e v="#N/A"><tpls><tpl item="0"/></tpls><tpls><tpl item="1"/></tpls></e>',
            '<m><x v="2147483648"/></m>',
            '<b v="0"><tpls/></b>',
        ].map((item) => records(`<r>${item}</r>`)),
    ])('记录解析错误包含记录 Part 路径，失败不缓存 %s', (xml) => {
        const parts = workbook(xml);
        expect(parts.pivotCacheDefinitions()).toHaveLength(1);
        const error = expect.objectContaining({
            code: 'INVALID_PIVOT_CACHE_RECORDS',
            path: '/custom/data/rows.xml',
        });
        expect(() => parts.pivotCacheRecords(0)).toThrowError(error);
        expect(() => parts.pivotCacheRecords(0)).toThrowError(error);
    });
});
