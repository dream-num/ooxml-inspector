import { parsePositiveFixedPercentage } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseSignedInt, parseUnsignedInt, trimXmlWs } from '../../../common/xml-attr.js';
import type { SlideContext } from '../../common-slide/context.js';

export function uint(ctx: SlideContext, tag: XmlStartTag, name: string) {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    return parseUnsignedInt(raw) ?? ctx.fail(`Invalid ${tag.name}/@${name}`);
}

export function int(ctx: SlideContext, tag: XmlStartTag, name: string) {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    return parseSignedInt(raw) ?? ctx.fail(`Invalid ${tag.name}/@${name}`);
}

/** ST_TLTime 同时用于毫秒时长和千分之一次数。 */
export function time(
    ctx: SlideContext,
    tag: XmlStartTag,
    name: string,
): number | 'indefinite' | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    if (trimXmlWs(raw) === 'indefinite') return 'indefinite';
    return parseUnsignedInt(raw) ?? ctx.fail(`Invalid ${tag.name}/@${name}`);
}

export function percent(
    ctx: SlideContext,
    tag: XmlStartTag,
    name: string,
    parse = parsePositiveFixedPercentage,
) {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    return parse(raw, ctx.dmlNs, `${tag.name}/@${name}`, 'INVALID_DRAWING', ctx.path);
}

export function empty(ctx: SlideContext, tag: XmlStartTag) {
    ctx.sequence(tag, [], () => {}, { pmlOnly: true });
}

export function choice<T>(
    ctx: SlideContext,
    tag: XmlStartTag,
    read: (item: XmlStartTag) => T,
): T | undefined {
    let result: T | undefined;
    ctx.sequence(
        tag,
        ['#choice'],
        (item) => {
            result = read(item);
        },
        { pmlOnly: true, classify: () => '#choice' },
    );
    return result;
}
