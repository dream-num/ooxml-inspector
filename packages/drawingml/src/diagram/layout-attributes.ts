import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseSignedInt, parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../common/values.js';
import type { DiagramContext } from './context.js';
import type { DiagramDouble } from './layout-types.js';
import { axisTypes, elementTypes, functionValues } from './layout-values.js';

export function double(
    ctx: DiagramContext,
    tag: XmlStartTag,
    key: string,
): DiagramDouble | undefined {
    const raw = tag.attr(key);
    if (raw === undefined) return undefined;
    const v = trimXmlWs(raw);
    if (v === 'NaN' || v === 'INF' || v === '-INF') return v;
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(v) || !Number.isFinite(Number(v)))
        ctx.fail(`Invalid ${tag.name}/@${key}: ${JSON.stringify(raw)}`);
    return Number(v);
}

export function conditionValue(ctx: DiagramContext, tag: XmlStartTag) {
    const val = trimXmlWs(ctx.required(tag.attr('val'), 'if/@val'));
    if (val === 'true' || val === 'false' || functionValues.some((x) => x === val)) return val;
    parseSignedInt(val, 'if/@val', 'INVALID_DRAWING', ctx.path);
    return val;
}

export function iterator(ctx: DiagramContext, tag: XmlStartTag) {
    function list<T>(key: string, parse: (raw: string) => T) {
        const raw = tag.attr(key);
        if (raw === undefined) return undefined;
        const value = trimXmlWs(raw);
        return value === '' ? [] : value.split(/[ \t\r\n]+/).map(parse);
    }
    function tokens<T extends string>(key: string, values: readonly T[]) {
        return list(
            key,
            (raw) =>
                values.find((x) => x === raw) ?? ctx.fail(`Invalid ${tag.name}/@${key}: ${raw}`),
        );
    }
    return {
        axis: tokens('axis', axisTypes),
        ptType: tokens('ptType', elementTypes),
        hideLastTrans: list('hideLastTrans', (raw) =>
            parseXmlBoolean(raw, 'hideLastTrans', 'INVALID_DRAWING', ctx.path),
        ),
        st: list('st', (raw) => parseSignedInt(raw, 'st', 'INVALID_DRAWING', ctx.path)),
        cnt: list('cnt', (raw) => parseUnsignedInt(raw, 'cnt', 'INVALID_DRAWING', ctx.path)),
        step: list('step', (raw) => parseSignedInt(raw, 'step', 'INVALID_DRAWING', ctx.path)),
    };
}
