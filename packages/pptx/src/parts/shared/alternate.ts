import type { XmlStartTag } from '@ooxml-inspector/xml';
import { trimXmlWs } from '../../common/xml-attr.js';
import type { SlideContext } from '../common-slide/context.js';
export const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export function isAlternate(tag: XmlStartTag) {
    return tag.namespace === MC_NS && tag.name === 'AlternateContent';
}

export function checkBranchAttributes(ctx: SlideContext, tag: XmlStartTag) {
    for (const attr of tag.attrs()) {
        if (
            (!attr.namespace && !(tag.name === 'Choice' && attr.name === 'Requires')) ||
            (attr.namespace === MC_NS && attr.name === 'Requires') ||
            (attr.namespace === 'http://www.w3.org/XML/1998/namespace' &&
                (attr.name === 'lang' || attr.name === 'space'))
        ) {
            ctx.fail(`Invalid attribute ${attr.name} on <mc:${tag.name}>`);
        }
    }
}

export function readRequires(ctx: SlideContext, branch: XmlStartTag) {
    const requires = branch.attr('Requires') ?? '';
    const trimmed = trimXmlWs(requires);
    if (!trimmed) ctx.fail('Missing Requires on <mc:Choice>');
    const requiresNamespaces = trimmed.split(/[ \t\r\n]+/).map((prefix) => {
        if (prefix === 'xmlns' || prefix.includes(':'))
            ctx.fail(`Invalid prefix ${prefix} in Requires`);
        return branch.resolveNamespace(prefix) ?? ctx.fail(`Unbound prefix ${prefix} in Requires`);
    });
    return { requires, requiresNamespaces };
}
