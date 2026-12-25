import { describe, expect, it } from 'vitest';

import { XlsxError } from '../../../src/errors.js';
import { resolveCellValue } from '../../../src/facade/worksheet/cell-value.js';
import type { Cell } from '../../../src/parts/worksheet/index.js';

function makeCell(overrides: Partial<Cell>): Cell {
    return {
        extLst: [],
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
        });
        expect(resolveCellValue(makeCell({ t: 'n', v: undefined }))).toEqual({
            value: null,
            valueType: 'empty',
        });
        expect(
            resolveCellValue(makeCell({ t: 's', v: '1' }), { sharedStrings: ['zero', 'one'] }),
        ).toEqual({
            value: 'one',
            valueType: 'string',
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
        });
        // t="str" + <v/> 为缓存空字符串，与未缓存（v === undefined）区分
        expect(resolveCellValue(makeCell({ t: 'str', v: '' }))).toEqual({
            value: '',
            valueType: 'string',
        });
        expect(resolveCellValue(makeCell({ t: 'str', v: 'A_x0020_B' }))).toEqual({
            value: 'A B',
            valueType: 'string',
        });
        expect(resolveCellValue(makeCell({ t: 'str', v: undefined }))).toEqual({
            value: null,
            valueType: 'empty',
        });
        expect(resolveCellValue(makeCell({ t: 'b', v: '1' }))).toEqual({
            value: true,
            valueType: 'boolean',
        });
        expect(resolveCellValue(makeCell({ t: 'b', v: '0' }))).toEqual({
            value: false,
            valueType: 'boolean',
        });
        expect(resolveCellValue(makeCell({ t: 'e', v: '#DIV/0!' }))).toEqual({
            value: '#DIV/0!',
            valueType: 'error',
        });
        expect(resolveCellValue(makeCell({ t: 'd', v: '2026-12-16T00:00:00Z' }))).toEqual({
            value: 46372,
            valueType: 'number',
        });
    });

    it.each([
        ['2024-03-15', 45366],
        ['2024-03-15Z', 45366],
        ['2024-03-15T12:30', 45366.520833333336],
        ['2024-03-15T12:30Z', 45366.520833333336],
        ['2024-03-15T12:30:00', 45366.520833333336],
        ['2024-03-15T12:30:00Z', 45366.520833333336],
        ['2024-03-15T12:30:00.5', 45366.520839120371],
        ['2024-03-15T12:30:00.5Z', 45366.520839120371],
        ['2024-03-15T12:30:00.001', 45366.520833344905],
        ['2024-03-15T12:30:00.123', 45366.520834756942],
        ['2024-03-15T12:30:00.125', 45366.520834780094],
        ['2024-03-15T12:30:00.999', 45366.520844895836],
        ['12:30:00', 0.52083333333333337],
        ['12:30:00Z', 0.52083333333333337],
        ['00:00:00', 0],
        ['24:00:00', 1],
        ['2024-03-15T24:00:00', 45367],
        ['1900-01-01', 1],
        ['1900-02-28', 59],
        ['1900-02-29', 60],
        ['1900-02-29T12:00:00', 60.5],
        ['1900-03-01', 61],
        ['2000-02-29', 36585],
        ['9999-12-31', 2958465],
    ] as const)('按 1900 日期系统转换 %s', (v, value) => {
        expect(resolveCellValue(makeCell({ t: 'd', v }))).toEqual({ value, valueType: 'number' });
    });

    it.each([
        ['1904-01-01', 0],
        ['1904-01-02', 1],
        ['2024-03-15', 43904],
        ['2024-03-15T12:30:00.5', 43904.520839120371],
        ['12:30:00', 0.52083333333333337],
    ] as const)('按 1904 日期系统转换 %s', (v, value) => {
        expect(resolveCellValue(makeCell({ t: 'd', v }), { date1904: true })).toEqual({
            value,
            valueType: 'number',
        });
    });

    it.each(['1', '12', '123', '999', '0001', '1234', '12345', '123456'])(
        '按输入精度保留小数秒 .%s',
        (digits) => {
            const v = `00:00:00.${digits}`;
            expect(resolveCellValue(makeCell({ t: 'd', v })).value).toBe(
                Number(`0.${digits}`) / 86400,
            );
        },
    );

    it.each([
        ['1899-12-31', false],
        ['1903-12-31', true],
        ['1900-02-29', true],
        ['0001-01-01', false],
    ] as const)('早于日期系统起点的 %s 解析为 Excel 错误值', (v, date1904) => {
        expect(resolveCellValue(makeCell({ t: 'd', v }), { date1904 })).toEqual({
            value: '#VALUE!',
            valueType: 'error',
        });
    });

    it.each([undefined, ''])('日期缺失或为空时保持空值（%s）', (v) => {
        expect(resolveCellValue(makeCell({ t: 'd', v }))).toEqual({
            value: null,
            valueType: 'empty',
        });
    });

    it.each([
        'not-a-date',
        ' ',
        'Z',
        '2024-03',
        '0000-01-01',
        '1900-01-00',
        '2024-00-01',
        '2024-13-01',
        '2023-02-29',
        '2100-02-29',
        '2024-02-30',
        '2024-04-31',
        '2024-03-15T',
        '2024-03-15 12:30:00',
        '12:30',
        '12:30:60',
        '12:60:00',
        '12:30:00.',
        '24:01:00',
        '24:00:00.1',
        '25:00:00',
        '2024-03-15T24:01:00',
        '2024-03-15T12:30:00+08:00',
        '2024-03-15T12:30:00-05:00',
        '2024-03-15T12:30:00+00:00',
        '2024-03-15T12:30:00ZZ',
    ])('拒绝非法或不支持的日期 %s', (v) => {
        expectErrorCode(() => resolveCellValue(makeCell({ t: 'd', v })), 'INVALID_CELL_VALUE');
    });

    it('解析日期和空共享字符串索引时不读取字符串表', () => {
        const options = {
            get sharedStrings(): readonly string[] {
                throw new Error('不应读取共享字符串表');
            },
        };
        expect(resolveCellValue(makeCell({ t: 'd', v: '2024-03-15' }), options).value).toBe(45366);
        expect(resolveCellValue(makeCell({ t: 's', v: ' ' }), options).value).toBeNull();
    });

    it('throws typed XlsxError on out-of-bounds shared string index and malformed numeric/boolean values', () => {
        expectErrorCode(
            () => resolveCellValue(makeCell({ t: 's', v: '5' }), { sharedStrings: ['only'] }),
            'INVALID_SHARED_STRING_INDEX',
        );
        expectErrorCode(
            () => resolveCellValue(makeCell({ t: 's', v: 'bad' }), { sharedStrings: ['only'] }),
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

it('字符串缓存仅裁剪首尾 XML 空白，保留内部空白、其他空格和空字符串类型', () => {
    const v = ' \t\r\n\u00a0A \t B\u3000\n\r\t ';
    expect(resolveCellValue(makeCell({ t: 'str', v })).value).toBe('\u00a0A \t B\u3000');
    expect(resolveCellValue(makeCell({ t: 'str', v, vPreserveSpace: true })).value).toBe(v);
    expect(resolveCellValue(makeCell({ t: 'str', v: ' \t\r\n', vPreserveSpace: false }))).toEqual({
        value: '',
        valueType: 'string',
    });
    expect(resolveCellValue(makeCell({ t: 's', v: '0' }), { sharedStrings: [' A '] }).value).toBe(
        ' A ',
    );
});

it('内联富文本按各段的 xml:space 处理空白，拼接后不再裁剪', () => {
    const cell = makeCell({
        t: 'inlineStr',
        is: {
            t: undefined,
            r: [
                { rPr: undefined, t: ' A ', preserveSpace: true },
                { rPr: undefined, t: '\tB\r\n' },
                { rPr: undefined, t: ' C ', preserveSpace: false },
            ],
            rPh: [],
            phoneticPr: undefined,
        },
    });
    expect(resolveCellValue(cell).value).toBe(' A BC');
});
