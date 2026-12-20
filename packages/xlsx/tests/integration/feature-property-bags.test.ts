import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag';
const target = 'featurePropertyBag/featurePropertyBag.xml';

// 在原生样式样张的内存副本中追加功能属性包，复现两个映射槽指向同一属性包的写法。
function withBags(body: string) {
    const path = new URL(
        '../fixtures/excel-native/styles/named-style-local-overrides.xlsx',
        import.meta.url,
    );
    const files = unzipSync(readFileSync(path));
    function insert(file: string, before: string, text: string) {
        const bytes = files[file];
        if (!bytes) throw new Error(file);
        files[file] = strToU8(strFromU8(bytes).replace(before, text + before));
    }
    insert(
        '[Content_Types].xml',
        '</Types>',
        `<Override PartName="/xl/${target}" ContentType="application/vnd.ms-excel.featurepropertybag+xml"/>`,
    );
    insert(
        'xl/_rels/workbook.xml.rels',
        '</Relationships>',
        `<Relationship Id="fp" Type="http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag" Target="${target}"/>`,
    );
    insert(
        'xl/styles.xml',
        '</xf></cellXfs>',
        `<extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}"><xfComplement xmlns="${ns}" i="1"/></ext></extLst>`,
    );
    files[`xl/${target}`] = strToU8(
        `<FeaturePropertyBags xmlns="${ns}">${body}</FeaturePropertyBags>`,
    );
    return openWorkbook(zipSync(files));
}

it('保留样式索引与两个重复的属性包映射', () => {
    const wb = withBags(`<bag type="Checkbox"/>
        <bag type="XFControls"><bagId k="CellControl">0</bagId></bag>
        <bag type="XFComplement"><bagId k="XFControls">1</bagId></bag>
        <bag type="XFComplements" extRef="XFComplementsMapperExtRef">
            <a k="MappedFeaturePropertyBags"><bagId>2</bagId><bagId>2</bagId></a>
        </bag>`);
    expect(wb.parts.styles()?.cellXfs.at(-1)?.extLst).toMatchObject([
        { type: 'xfComplement', i: 1 },
    ]);
    const data = wb.parts.featurePropertyBags();
    expect(data?.bags[3]).toMatchObject({
        type: 'XFComplements',
        extRef: 'XFComplementsMapperExtRef',
        properties: [
            {
                type: 'a',
                k: 'MappedFeaturePropertyBags',
                items: [
                    { type: 'bagId', value: 2 },
                    { type: 'bagId', value: 2 },
                ],
            },
        ],
    });
    expect(data?.count).toBeUndefined();
});

it('损坏的功能属性包不影响命名样式、单元格和 XF 扩展的读取', () => {
    const wb = withBags('<bag/>');
    const probe = wb.namedStyle('Probe');
    expect(probe).toBeDefined();
    expect(wb.worksheet('Style')?.cell('C1').style()?.namedStyle).toBe(probe);
    expect(wb.parts.styles()?.cellXfs.at(-1)?.extLst[0]?.type).toBe('xfComplement');
    expect(wb.parts.featurePropertyBags).toThrowError(
        expect.objectContaining({ code: 'INVALID_FEATURE_PROPERTY_BAGS', path: `/xl/${target}` }),
    );
});
