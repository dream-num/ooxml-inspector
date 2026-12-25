import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS, SPREADSHEET_NS, X14, X15 } from '../../src/common/namespace.js';
import {
    type X14PivotCachesExtension,
    type X15PivotCachesExtension,
    openWorkbook,
} from '../../src/index.js';

const uri14 = '{876f7934-8845-4945-9796-88d515c7aa90}';
const uri15 = '{841E416B-1EF1-43b6-AB56-02D37102CBD5}';
const standard = '<pivotCaches><pivotCache cacheId="0" r:id="def0"/></pivotCaches>';
const x14 = `<ext uri="${uri14}"><x14:pivotCaches><pivotCache cacheId="1" r:id="def1"/></x14:pivotCaches></ext>`;
const x15 = `<ext uri="${uri15}"><x15:pivotCaches><pivotCache cacheId="2" r:id="def2"/></x15:pivotCaches></ext>`;
const ns = `xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"`;
const rels = (body: string) =>
    strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
    );

function files(extensions = x14 + x15, root = standard) {
    const parts: Record<string, Uint8Array> = {
        '[Content_Types].xml':
            strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/></Types>`),
        '_rels/.rels': rels(
            `<Relationship Id="book" Type="${OFFICE_REL_NS}/officeDocument" Target="book.xml"/>`,
        ),
        'book.xml': strToU8(`<workbook ${ns} xmlns:x14="${X14}" xmlns:x15="${X15}">
            ${root}<extLst>${extensions}</extLst></workbook>`),
    };
    let links = '';
    for (const id of [2, 1, 0]) {
        links += `<Relationship Id="def${id}" Type="${OFFICE_REL_NS}/pivotCacheDefinition" Target="cache${id}.xml"/>`;
        parts[`cache${id}.xml`] = strToU8(`<pivotCacheDefinition ${ns} r:id="rows">
            <cacheSource type="worksheet"/><cacheFields><cacheField name="A"/></cacheFields>
        </pivotCacheDefinition>`);
        parts[`_rels/cache${id}.xml.rels`] = rels(
            `<Relationship Id="rows" Type="${OFFICE_REL_NS}/pivotCacheRecords" Target="rows${id}.xml"/>`,
        );
        parts[`rows${id}.xml`] = strToU8(
            `<pivotCacheRecords ${ns}><r><n v="${id}"/></r></pivotCacheRecords>`,
        );
    }
    parts['_rels/book.xml.rels'] = rels(links);
    return parts;
}

it('区分标准、x14 和 x15 引用，保留 URI 原文并按声明顺序读取定义', () => {
    const unknown = '<ext uri="other"><x14:pivotCaches/></ext>';
    const { parts } = openWorkbook(zipSync(files(x14 + unknown + x15)));
    const [first, middle, last] = parts.workbook.extLst;
    expect(parts.workbook.pivotCaches).toEqual([{ cacheId: 0, rId: 'def0' }]);
    expect(first).toEqual({
        type: 'x14PivotCaches',
        uri: uri14,
        pivotCaches: [{ cacheId: 1, rId: 'def1' }],
    } satisfies X14PivotCachesExtension);
    expect(last).toEqual({
        type: 'x15PivotCaches',
        uri: uri15,
        pivotCaches: [{ cacheId: 2, rId: 'def2' }],
    } satisfies X15PivotCachesExtension);
    expect(middle).toMatchObject({ type: 'unknown', uri: 'other' });
    if (middle?.type === 'unknown') expect(middle.node.child('pivotCaches')?.namespace).toBe(X14);

    const defs = parts.pivotCacheDefinitions();
    expect(defs.map((def) => def.path)).toEqual(['/cache0.xml', '/cache1.xml', '/cache2.xml']);
    expect(parts.pivotCacheDefinitions()).toBe(defs);
    for (const id of [0, 1, 2]) {
        expect(parts.pivotCacheDefinition(id)).toBe(defs[id]);
        expect(parts.pivotCacheRecords(id)?.records).toMatchObject([
            { items: [{ type: 'n', v: id }] },
        ]);
    }
    expect(parts.pivotCacheDefinition(3)).toBeUndefined();
    expect(parts.pivotCacheRecords(3)).toBeUndefined();
});

it('仅有扩展时按扩展及容器内顺序保留重复目标，时间线引用独立', () => {
    const timeline = `<ext uri="{A2CB5862-8E78-49C6-8D9D-AF26E26ADB89}"><x15:timelineCachePivotCaches>
        <pivotCache cacheId="2" r:id="other"/><pivotCache cacheId="9" r:id="missing"/>
    </x15:timelineCachePivotCaches></ext>`;
    const extra = x14.replace(
        '</x14:pivotCaches>',
        '<pivotCache cacheId="3" r:id="def2"/></x14:pivotCaches>',
    );
    const { parts } = openWorkbook(zipSync(files(x15 + timeline + extra, '')));
    expect(parts.workbook.pivotCaches).toEqual([]);
    expect(parts.workbook.extLst[1]?.type).toBe('timelineCachePivotCaches');
    expect(parts.pivotCacheDefinition(9)).toBeUndefined();
    const defs = parts.pivotCacheDefinitions();
    expect(defs.map((def) => def.path)).toEqual(['/cache2.xml', '/cache1.xml', '/cache2.xml']);
    expect(defs[0]).toBe(defs[2]);
    expect(parts.pivotCacheDefinition(3)).toBe(defs[0]);
    expect(parts.pivotCacheRecords(3)).toBe(parts.pivotCacheRecords(2));
});

it('扩展定义损坏或缺失时仍可单取标准缓存，批取失败不缓存部分结果', () => {
    const { 'cache2.xml': _definition, '_rels/cache2.xml.rels': _rels, ...archive } = files();
    archive['cache1.xml'] = strToU8('<other/>');
    const { parts } = openWorkbook(zipSync(archive));
    const first = parts.pivotCacheDefinition(0);
    expect(first?.path).toBe('/cache0.xml');
    expect(parts.pivotCacheRecords(0)?.path).toBe('/rows0.xml');
    expect(parts.pivotCacheDefinition(9)).toBeUndefined();
    const error = (id: number) =>
        expect.objectContaining({
            code: 'INVALID_PIVOT_CACHE_DEFINITION',
            path: `/cache${id}.xml`,
        });
    expect(() => parts.pivotCacheDefinitions()).toThrowError(error(1));
    expect(() => parts.pivotCacheDefinitions()).toThrowError(error(1));
    expect(() => parts.pivotCacheDefinition(1)).toThrowError(error(1));
    expect(() => parts.pivotCacheDefinition(2)).toThrowError(error(2));
    expect(parts.pivotCacheDefinition(0)).toBe(first);
});

it('单取扩展定义时跳过更早声明的损坏定义', () => {
    const archive = files();
    archive['cache0.xml'] = strToU8('<other/>');
    archive['cache1.xml'] = strToU8('<other/>');
    const { parts } = openWorkbook(zipSync(archive));
    expect(parts.pivotCacheDefinition(2)?.path).toBe('/cache2.xml');
    expect(parts.pivotCacheRecords(2)?.path).toBe('/rows2.xml');
});

it('扩展记录损坏或缺失不影响定义和其他记录', () => {
    const { 'rows1.xml': _rows, ...archive } = files();
    archive['rows2.xml'] = strToU8('<other/>');
    const { parts } = openWorkbook(zipSync(archive));
    expect(parts.pivotCacheDefinition(0)?.path).toBe('/cache0.xml');
    expect(parts.pivotCacheDefinitions()).toHaveLength(3);
    expect(parts.pivotCacheRecords(0)?.path).toBe('/rows0.xml');
    for (const id of [1, 2]) {
        expect(() => parts.pivotCacheRecords(id)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_RECORDS',
                path: `/rows${id}.xml`,
            }),
        );
    }
});
