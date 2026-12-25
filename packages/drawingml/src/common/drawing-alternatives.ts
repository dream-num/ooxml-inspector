import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { trimXmlWs } from './values.js';
export const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
interface Context {
    readonly r: XmlReader;
    readonly main: string;
    readonly ns: string;
    fail(reason: string): never;
}

function checkMcAttributes(ctx: Context, tag: XmlStartTag) {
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

/** 绘图对象与锚点的兼容分支，分支内容由各自的宿主解析。 */
export function readDrawingAlternatives<T>(ctx: Context, tag: XmlStartTag, read: () => T) {
    checkMcAttributes(ctx, tag);
    const choices: (T & {
        readonly requires: string;
        readonly requiresNamespaces: readonly string[];
    })[] = [];
    let fallback: T | undefined;
    ctx.r.readChildren((branch) => {
        if (branch.namespace === ctx.ns || branch.namespace === ctx.main)
            ctx.fail('Unexpected child in <mc:AlternateContent>');
        if (branch.namespace !== MC_NS) return;
        checkMcAttributes(ctx, branch);
        if (branch.name === 'Choice' && !fallback) {
            const requires = branch.attr('Requires') ?? '';
            const prefixes = trimXmlWs(requires);
            if (!prefixes) ctx.fail('Missing Requires on <mc:Choice>');
            const requiresNamespaces = prefixes.split(/[ \t\r\n]+/).map((prefix) => {
                if (prefix === 'xmlns' || prefix.includes(':'))
                    ctx.fail(`Invalid prefix ${prefix} in Requires`);
                return (
                    branch.resolveNamespace(prefix) ??
                    ctx.fail(`Unbound prefix ${prefix} in Requires`)
                );
            });
            choices.push({ requires, requiresNamespaces, ...read() });
        } else if (branch.name === 'Fallback' && choices.length && !fallback) fallback = read();
        else ctx.fail(`Unexpected <mc:${branch.name}> in <mc:AlternateContent>`);
    });
    if (!choices.length) ctx.fail('Missing <mc:Choice>');
    return { type: 'alternateContent' as const, choices, fallback };
}
