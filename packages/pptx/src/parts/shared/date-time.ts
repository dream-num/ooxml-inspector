import { trimXmlWs } from '../../common/xml-attr.js';

// XML Schema 1.0 §3.2.7。避免转换成 Date 导致时区改变或小数秒精度丢失。
const DATE_TIME =
    /^-?(\d{4}|[1-9]\d{4,})-(\d\d)-(\d\d)T(\d\d):(\d\d):(\d\d)(?:\.(\d+))?(?:Z|[+-](?:(?:0\d|1[0-3]):[0-5]\d|14:00))?$/;
export function parseDateTime(raw: string): string | undefined {
    const value = trimXmlWs(raw);
    const m = DATE_TIME.exec(value);
    if (!m?.[1] || m[1] === '0000') return undefined;
    // 闰年只取决于末四位，大年份不经过浮点近似。
    const year = Number(m[1].slice(-4));
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
    const limit = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][Number(m[2]) - 1];
    if (!limit || Number(m[3]) < 1 || Number(m[3]) > limit) return undefined;
    if (Number(m[4]) > 24 || Number(m[5]) > 59 || Number(m[6]) > 59) return undefined;
    if (m[4] === '24' && (m[5] !== '00' || m[6] !== '00' || /[1-9]/.test(m[7] ?? '')))
        return undefined;
    return value;
}
