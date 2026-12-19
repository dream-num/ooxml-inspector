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

/** 读取有序多态列表中的 MCE 条目。分支可以为空，是否允许空宿主列表由调用方判断。 */
export function readListAlternate<T>(
    ctx: SlideContext,
    tag: XmlStartTag,
    read: (branch: XmlStartTag) => T,
) {
    checkBranchAttributes(ctx, tag);
    const choices: (ReturnType<typeof readRequires> & T)[] = [];
    let fallback: T | undefined;
    ctx.r.readChildren((branch) => {
        if (branch.namespace === ctx.pmlNs)
            ctx.fail(`Unexpected <${branch.name}> in <mc:AlternateContent>`);
        if (branch.namespace !== MC_NS) return;
        checkBranchAttributes(ctx, branch);
        if (branch.name === 'Choice' && fallback === undefined)
            choices.push({ ...readRequires(ctx, branch), ...read(branch) });
        else if (branch.name === 'Fallback' && choices.length && fallback === undefined)
            fallback = read(branch);
        else ctx.fail(`Unexpected <mc:${branch.name}> in <mc:AlternateContent>`);
    });
    if (!choices.length) ctx.fail('Missing <mc:Choice> in <mc:AlternateContent>');
    return { type: 'alternateContent' as const, choices, fallback };
}
