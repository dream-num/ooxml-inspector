import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { PartParseContext } from '../../common/part-base.js';
import { trimXmlWs } from '../../common/xml-attr.js';

const GUID = /^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$/;

export function parseGuid(raw: string, allowLowercase = false) {
    const value = trimXmlWs(raw);
    return GUID.test(value) && (allowLowercase || value === value.toUpperCase())
        ? value
        : undefined;
}

// 节与现代批注作者均使用 ST_Guid。小写在 PowerPoint 中可读，保留原大小写并记录诊断。
export function readGuid(
    ctx: PartParseContext,
    tag: XmlStartTag,
    fail: (reason: string) => never,
): string {
    const element = tag.name;
    const raw = tag.attr('id') ?? fail(`Missing ${element}/@id`);
    const id = parseGuid(raw, true) ?? fail(`Invalid ${element}/@id`);
    if (id !== id.toUpperCase())
        ctx.warn(
            'INVALID_VALUE',
            `Non-standard ${element}/@id ${JSON.stringify(raw)} in ${ctx.path}`,
            { element, attribute: 'id', rawValue: raw },
        );
    return id;
}
