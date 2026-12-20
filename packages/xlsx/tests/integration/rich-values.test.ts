import { readFileSync } from 'node:fs';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

const file = new URL(
    '../fixtures/excel-native/worksheet/arrays-and-data-tables.xlsx',
    import.meta.url,
);

it('独立核对 Excel 原生错误值、结构和全局标志，缺少图片关系表时返回 undefined', () => {
    const wb = openWorkbook(readFileSync(file));
    const parts = wb.parts;
    const d = parts.richValueData();
    expect(d?.path).toBe('/xl/richData/rdrichvalue.xml');
    expect(d?.rv).toStrictEqual([{ s: 0, fb: undefined, v: ['0', '8', '2', '1'] }]);
    expect(parts.richValueStructure()?.s).toEqual([
        {
            t: '_error',
            k: ['colOffset', 'errorType', 'rwOffset', 'subType'].map((n) => ({ n, t: 'i' })),
        },
    ]);
    const info = parts.richValueTypes();
    expect(info?.global?.keyFlags).toHaveLength(10);
    expect(info?.global?.keyFlags[0]?.flag[0]).toEqual({ name: 'ExcludeFromFile', value: true });
    expect(info?.types).toBeUndefined();
    expect(parts.richValueRels()).toBeUndefined();
    expect(wb.diagnostics()).toEqual([]);
});

it('富值正文损坏不影响打开和元数据访问', () => {
    const files = unzipSync(readFileSync(file));
    files['xl/richData/rdrichvalue.xml'] = strToU8('<wrong/>');
    const parts = openWorkbook(zipSync(files)).parts;
    expect(parts.metadata()?.path).toBe('/xl/metadata.xml');
    expect(() => parts.richValueData()).toThrowError(
        expect.objectContaining({
            code: 'INVALID_RICH_VALUE_DATA',
            path: '/xl/richData/rdrichvalue.xml',
        }),
    );
});

it('从原生富值数据的关系逐级定位五个辅助部件，损坏的中间正文不阻塞下游', () => {
    const files = unzipSync(readFileSync(file));
    const folder = 'xl/richData/';
    const rd = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
    const web = 'http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage';
    const rel = (id: string, type: string, file: string, version = '2017/06') =>
        `<Relationship Id="${id}" Type="http://schemas.microsoft.com/office/${version}/relationships/${type}" Target="${file}"/>`;
    const relations = (body: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
        );
    files[`${folder}_rels/rdrichvalue.xml.rels`] = relations(
        rel('a', 'rdArray', 'a.xml') +
            rel('p', 'rdSupportingPropertyBag', 'bags.xml') +
            rel('w', 'rdRichValueWebImage', 'web.xml', '2020/07'),
    );
    files[`${folder}_rels/bags.xml.rels`] = relations(
        rel('s', 'rdSupportingPropertyBagStructure', 'keys.xml') +
            rel('styles', 'richStyles', 'formats.xml'),
    );
    files[`${folder}a.xml`] = strToU8(
        `<arrayData xmlns="${rd}" count="1"><a r="1"><v t="r">0</v></a></arrayData>`,
    );
    files[`${folder}keys.xml`] = strToU8(
        `<spbStructures xmlns="${rd}" count="1"><s><k n="Title" t="s"/></s></spbStructures>`,
    );
    files[`${folder}formats.xml`] = strToU8(
        `<richStyleSheet xmlns="${rd}"><richStyles><rSty dxfid="42"/></richStyles></richStyleSheet>`,
    );
    files[`${folder}web.xml`] = strToU8(
        `<webImagesSrd xmlns="${web}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><webImageSrd><address r:id="unresolved"/></webImageSrd></webImagesSrd>`,
    );
    files[`${folder}bags.xml`] = strToU8(
        `<supportingPropertyBags xmlns="${rd}"><spbData count="1"><spb s="0"><v>Text</v></spb></spbData></supportingPropertyBags>`,
    );
    const p = openWorkbook(zipSync(files)).parts;
    expect(p.richValueData()?.rv).toHaveLength(1);
    expect(p.richValueArray()?.a[0]?.v).toEqual([{ t: 'r', value: '0' }]);
    expect(p.supportingPropertyBagData()?.spbData?.spb[0]?.v).toEqual(['Text']);
    expect(p.supportingPropertyBagStructure()?.s[0]?.k).toEqual([{ n: 'Title', t: 's' }]);
    expect(p.richStyles()?.richStyles[0]?.dxfid).toBe(42);
    expect(p.richValueWebImage()?.webImageSrd[0]?.address?.rId).toBe('unresolved');
    files[`${folder}bags.xml`] = strToU8('<wrong/>');
    const broken = openWorkbook(zipSync(files)).parts;
    expect(broken.supportingPropertyBagData).toThrowError(
        expect.objectContaining({ code: 'INVALID_SUPPORTING_PROPERTY_BAG_DATA' }),
    );
    expect(broken.richStyles()?.richStyles[0]?.dxfid).toBe(42);
    expect(broken.supportingPropertyBagStructure()?.count).toBe(1);
});
