import { describe, expect, it } from 'vitest';
import {
    parseDateTime,
    parseDecimalId,
    parseDecimalNumber,
    parseEighthPointMeasure,
    parseHexColor,
    parseHpsMeasure,
    parseOnOff,
    parseSignedTwipsMeasure,
    parseTwipsMeasure,
    parseUcharHex,
    parseUnsignedDecimalNumber,
} from '../../src/common/xml-attr.js';

describe('WordprocessingML 词法', () => {
    it.each([true, false])('CT_OnOff 属性省略、显式开关与非法值（Strict = %s）', (strict) => {
        expect(parseOnOff(undefined, strict)).toBe(true);
        for (const raw of ['true', '1', ' 1\t']) expect(parseOnOff(raw, strict)).toBe(true);
        for (const raw of ['false', '0']) expect(parseOnOff(raw, strict)).toBe(false);
        expect(parseOnOff('on', strict)).toBe(strict ? undefined : true);
        expect(parseOnOff('off', strict)).toBe(strict ? undefined : false);
        for (const raw of [
            '',
            ' ',
            ' on ',
            ' off ',
            'maybe',
            'TRUE',
            'False',
            'ON',
            '01',
            '2',
            '\u00a01',
        ]) {
            expect(parseOnOff(raw, strict)).toBeUndefined();
        }
    });

    it('十进制批注标识保留符号与前导零，只接受 XML 空白', () => {
        expect(parseDecimalId(' +0001 ')).toBe('+0001');
        expect(parseDecimalId('-000')).toBe('-000');
        expect(parseDecimalId('\u00a01')).toBeUndefined();
    });

    it('日期时间校验日历、午夜和时区，不归一化时间', () => {
        for (const value of [
            '2024-02-29T24:00:00.000',
            '2000-02-29T12:34:56.78+14:00',
            '2025-01-01T00:00:00-08:00',
            '2025-01-01T00:00:00Z',
        ])
            expect(parseDateTime(value)).toBe(value);
        for (const value of [
            '0000-01-01T00:00:00',
            '1900-02-29T00:00:00',
            '2025-04-31T00:00:00',
            '2025-01-01T24:00:00.1',
            '2025-01-01T00:00:00+14:01',
            '2025-01-01',
        ])
            expect(parseDateTime(value)).toBeUndefined();
    });

    it('xsd:integer 不截断为 32 位，超出安全整数范围保留原文', () => {
        expect(parseDecimalNumber('\t-004294967297\r\n')).toBe(-4294967297);
        expect(parseDecimalNumber('+007')).toBe(7);
        expect(parseDecimalNumber('-0')).toBe(0);
        expect(parseDecimalNumber('9007199254740991')).toBe(Number.MAX_SAFE_INTEGER);
        expect(parseDecimalNumber('-9007199254740993')).toBe('-9007199254740993');
        const large = '9'.repeat(400);
        expect(parseSignedTwipsMeasure(large)).toBe(large);
    });

    it('无符号整数按 unsignedLong 全值域校验', () => {
        for (const parse of [
            parseUnsignedDecimalNumber,
            parseTwipsMeasure,
            parseHpsMeasure,
            parseEighthPointMeasure,
        ]) {
            expect(parse('+00024')).toBe(24);
            expect(parse('0')).toBe(0);
            expect(parse('-0')).toBe(0);
            expect(parse('18446744073709551615')).toBe('18446744073709551615');
            expect(parse('+0018446744073709551615')).toBe('+0018446744073709551615');
            for (const raw of [
                '-1',
                '-9007199254740993',
                '18446744073709551616',
                '+0018446744073709551616',
                '9'.repeat(400),
            ]) {
                expect(parse(raw)).toBeUndefined();
            }
        }
    });

    it('长度仅在允许的分支保留单位、精度和符号', () => {
        for (const parse of [parseTwipsMeasure, parseSignedTwipsMeasure, parseHpsMeasure]) {
            expect(parse(' 720 ')).toBe(720);
            for (const unit of ['mm', 'cm', 'in', 'pt', 'pc', 'pi']) {
                const raw = `000.000000123456789012345${unit}`;
                expect(parse(raw)).toBe(raw);
            }
            expect(parse('0in')).toBe('0in');
            expect(parse('12pt')).toBe('12pt');
            for (const raw of [
                '1PT',
                ' 12pt ',
                '.5in',
                '1.in',
                '1 in',
                '1px',
                '1e3pt',
                '+1pt',
                '2%',
            ]) {
                expect(parse(raw)).toBeUndefined();
            }
        }
        expect(parseSignedTwipsMeasure('-720')).toBe(-720);
        expect(parseSignedTwipsMeasure('-12.7mm')).toBe('-12.7mm');
        expect(parseSignedTwipsMeasure(' -12.7mm ')).toBeUndefined();
        expect(parseTwipsMeasure('-0pt')).toBeUndefined();
        expect(parseHpsMeasure('-12pt')).toBeUndefined();
        expect(parseEighthPointMeasure('3pt')).toBeUndefined();
        expect(parseDecimalNumber('3pt')).toBeUndefined();
        expect(parseUnsignedDecimalNumber('3pt')).toBeUndefined();
    });

    it.each(['', ' ', '+', '-', '1.0', '1e2', '0x10', 'NaN', 'Infinity', '2 1', '\u00a07'])(
        '拒绝非法数字 %j',
        (raw) => {
            for (const parse of [
                parseDateTime,
                parseDecimalId,
                parseDecimalNumber,
                parseUnsignedDecimalNumber,
                parseTwipsMeasure,
                parseSignedTwipsMeasure,
                parseHpsMeasure,
                parseEighthPointMeasure,
            ]) {
                expect(parse(raw)).toBeUndefined();
            }
        },
    );

    it('十六进制按字节长度校验并保留大小写', () => {
        expect(parseHexColor('auto')).toBe('auto');
        expect(parseHexColor('00ABcd')).toBe('00ABcd');
        expect(parseUcharHex(' 0f ')).toBe('0f');
        for (const raw of ['', ' auto ', 'AUTO', '#123456', 'ABC', '12345G', 'FF123456', 'FF'])
            expect(parseHexColor(raw)).toBeUndefined();
        for (const raw of ['', '1', '0x', 'abc', 'auto', '123456'])
            expect(parseUcharHex(raw)).toBeUndefined();
    });
});
