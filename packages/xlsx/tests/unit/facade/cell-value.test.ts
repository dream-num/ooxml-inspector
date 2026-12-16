import { describe, expect, it } from 'vitest';

import { XlsxError } from '../../../src/errors.js';
import { resolveCellValue } from '../../../src/facade/cell-value.js';
import type { Cell } from '../../../src/parts/worksheet/index.js';

function makeCell(overrides: Partial<Cell>): Cell {
    return {
        ref: 'A1',
        row: 1,
        col: 1,
        t: undefined,
        s: undefined,
        cm: undefined,
        vm: undefined,
        ph: undefined,
        v: undefined,
        is: undefined,
        f: undefined,
        ...overrides,
    };
}

describe('facade/cell-value (resolveCellValue)', () => {
    it('resolves all standard cell types and distinguishes cached empty string from uncached formula', () => {
        expect(resolveCellValue(makeCell({ v: '42.5' }))).toEqual({
            value: 42.5,
            valueType: 'number',
            hasCachedValue: true,
        });
        expect(resolveCellValue(makeCell({ t: 'n', v: undefined }))).toEqual({
            value: null,
            valueType: 'empty',
            hasCachedValue: false,
        });
        expect(resolveCellValue(makeCell({ t: 's', v: '1' }), ['zero', 'one'])).toEqual({
            value: 'one',
            valueType: 'string',
            hasCachedValue: true,
        });
        expect(
            resolveCellValue(
                makeCell({
                    t: 'inlineStr',
                    is: {
                        t: undefined,
                        r: [
                            { rPr: undefined, t: 'In' },
                            { rPr: undefined, t: 'line' },
                        ],
                        rPh: [{ sb: 0, eb: 2, t: 'skip' }],
                        phoneticPr: undefined,
                    },
                }),
            ),
        ).toEqual({
            value: 'Inline',
            valueType: 'string',
            hasCachedValue: false,
        });
        // t="str" + <v/> 为缓存空字符串，hasCachedValue 为 true
        expect(resolveCellValue(makeCell({ t: 'str', v: '' }))).toEqual({
            value: '',
            valueType: 'string',
            hasCachedValue: true,
        });
        expect(resolveCellValue(makeCell({ t: 'str', v: 'A_x0020_B' }))).toEqual({
            value: 'A B',
            valueType: 'string',
            hasCachedValue: true,
        });
        expect(resolveCellValue(makeCell({ t: 'str', v: undefined }))).toEqual({
            value: null,
            valueType: 'empty',
            hasCachedValue: false,
        });
        expect(resolveCellValue(makeCell({ t: 'b', v: '1' }))).toEqual({
            value: true,
            valueType: 'boolean',
            hasCachedValue: true,
        });
        expect(resolveCellValue(makeCell({ t: 'b', v: '0' }))).toEqual({
            value: false,
            valueType: 'boolean',
            hasCachedValue: true,
        });
        expect(resolveCellValue(makeCell({ t: 'e', v: '#DIV/0!' }))).toEqual({
            value: '#DIV/0!',
            valueType: 'error',
            hasCachedValue: true,
        });
        expect(resolveCellValue(makeCell({ t: 'd', v: '2026-12-16T00:00:00Z' }))).toEqual({
            value: '2026-12-16T00:00:00Z',
            valueType: 'string',
            hasCachedValue: true,
        });
    });

    it('throws typed XlsxError on out-of-bounds shared string index and malformed numeric/boolean values', () => {
        expectErrorCode(
            () => resolveCellValue(makeCell({ t: 's', v: '5' }), ['only']),
            'INVALID_SHARED_STRING_INDEX',
        );
        expectErrorCode(
            () => resolveCellValue(makeCell({ t: 's', v: 'bad' }), ['only']),
            'INVALID_SHARED_STRING_INDEX',
        );
        expectErrorCode(
            () => resolveCellValue(makeCell({ t: 'n', v: '0x10' })),
            'INVALID_CELL_VALUE',
        );
        expectErrorCode(
            () => resolveCellValue(makeCell({ t: 'b', v: 'yes' })),
            'INVALID_CELL_VALUE',
        );
    });
});

function expectErrorCode(fn: () => void, code: string): void {
    try {
        fn();
        expect.unreachable(`expected ${code}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}
