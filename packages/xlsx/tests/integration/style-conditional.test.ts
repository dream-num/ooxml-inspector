import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

it.each(['synthetic', 'excel-resaved'])(
    '%s 保留单元格基础样式，按各自的 dxfId 关联条件格式',
    (source) => {
        const file = new URL(
            `../fixtures/${source}/styles/conditional-priority-over-table.xlsx`,
            import.meta.url,
        );
        const wb = openWorkbook(readFileSync(file));
        const ws = wb.worksheetAt(0);
        const styles = wb.parts.styles();
        if (!ws || !styles) throw new Error(source);
        expect(ws.parts.tables()[0]?.tableStyleInfo).toMatchObject({
            name: 'TableStyleMedium9',
            showRowStripes: true,
        });
        for (const ref of ['B2', 'B3']) {
            const cell = ws.cell(ref);
            expect(cell.style()).toMatchObject({
                numFmt: { id: 2, formatCode: '0.00' },
                fill: { fgColor: { rgb: 'C6EFCE' } },
            });
            const rules = cell
                .conditionalFormattings()[0]
                ?.rules.filter((r) => r.source === 'standard');
            if (!rules) throw new Error(ref);
            expect(rules.map((r) => [r.priority, r.dxfId, r.partModel.stopIfTrue])).toEqual(
                source === 'synthetic'
                    ? [
                          [2, 1, true],
                          [1, 0, false],
                      ]
                    : [
                          [1, 1, undefined],
                          [2, 0, true],
                      ],
            );
            for (const rule of rules) {
                expect(rule).toMatchObject({ operator: 'greaterThan', formulas: ['10'] });
                if (rule.dxfId === undefined) throw new Error(ref);
                const dxf = styles.dxfs[rule.dxfId];
                expect(rule.stopIfTrue).toBe(rule.partModel.stopIfTrue ?? false);
                expect(rule.style()?.partModel).toBe(dxf);
                const first = rule.priority === 1;
                expect(dxf?.font).toMatchObject(first ? { b: true } : { strike: true });
                expect(dxf?.fill?.patternFill?.bgColor?.rgb).toBe(first ? 'FFFFC7CE' : 'FF0066CC');
            }
        }
    },
);

it.each([
    {
        file: 'excel-native/styles/custom-table-styles.xlsx',
        uid: '{165B1EF8-E318-7F40-8B74-89FA6DE7647D}',
        header: 2,
        stripe: 0,
        conditional: 3,
    },
    {
        file: 'excel-resaved/styles/custom-table-style-uid.xlsx',
        uid: '{00000000-0011-0000-FFFF-FFFF00000000}',
        header: 3,
        stripe: 2,
        conditional: 0,
    },
])(
    '$file 按文件顺序读取表样式和各区域的差量格式索引',
    ({ file, uid, header, stripe, conditional }) => {
        const wb = openWorkbook(readFileSync(new URL(`../fixtures/${file}`, import.meta.url)));
        const ws = wb.worksheetAt(0);
        const styles = wb.parts.styles();
        expect(ws?.parts.tables()[0]?.tableStyleInfo?.name).toBe('StripeDemo');
        expect(styles?.tableStyles).toMatchObject({
            count: 2,
            tableStyles: [
                {
                    name: 'StripeDemo',
                    uid,
                    pivot: false,
                    table: undefined,
                    count: 2,
                    tableStyleElements: [
                        { type: 'headerRow', dxfId: header },
                        { type: 'firstRowStripe', dxfId: stripe },
                    ],
                },
                {
                    name: 'SummaryDemo',
                    uid: '{587FA0BA-5A84-1A44-BE51-0278642834D8}',
                    pivot: undefined,
                    table: false,
                    count: 1,
                    tableStyleElements: [{ type: 'totalRow', dxfId: 1 }],
                },
            ],
        });
        expect(styles?.dxfs[header]?.font?.b).toBe(true);
        expect(styles?.dxfs[stripe]?.font?.i).toBe(true);
        const rule = ws?.cell('B2').conditionalFormattings()[0]?.rules[0];
        expect(rule).toMatchObject({ source: 'standard', dxfId: conditional });
        expect(rule?.style()?.partModel).toBe(styles?.dxfs[conditional]);
        expect(styles?.dxfs[conditional]?.fill?.patternFill?.bgColor?.rgb).toBe('FFFFC7CE');
    },
);

it('表样式标识非法时，首次读取样式表才报错', () => {
    const file = new URL(
        '../fixtures/excel-native/styles/custom-table-styles.xlsx',
        import.meta.url,
    );
    const files = unzipSync(readFileSync(file));
    const xml = files['xl/styles.xml'];
    if (!xml) throw new Error('Missing styles');
    files['xl/styles.xml'] = strToU8(strFromU8(xml).replace(/xr9:uid="[^"]+"/, 'xr9:uid="bad"'));
    const wb = openWorkbook(zipSync(files));
    expect(wb.worksheetAt(0)?.parts.tables()[0]?.tableStyleInfo?.name).toBe('StripeDemo');
    expect(() => wb.parts.styles()).toThrow(
        expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/styles.xml' }),
    );
});
