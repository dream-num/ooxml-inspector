import { readFileSync } from 'node:fs';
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
                fill: { patternFill: { fgColor: { rgb: 'FFC6EFCE' } } },
            });
            const rules = cell.conditionalFormattings()[0]?.cfRules;
            if (!rules) throw new Error(ref);
            expect(rules.map((r) => [r.priority, r.dxfId, r.stopIfTrue])).toEqual(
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
                const first = rule.priority === 1;
                expect(dxf?.font).toMatchObject(first ? { b: true } : { strike: true });
                expect(dxf?.fill?.patternFill?.bgColor?.rgb).toBe(first ? 'FFFFC7CE' : 'FF0066CC');
            }
        }
    },
);
