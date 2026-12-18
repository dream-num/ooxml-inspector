import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import { readChartUnsignedInt } from './values.js';

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const C14_NS = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';

/**
 * 图表样式的显式备选分支。按文档顺序保留 Choice，不选择生效样式。
 * 未建模的分支内容可从图表 Part 的 xmlDocument() 读取。
 * @public
 */
export interface ChartStyleAlternatives {
    readonly choices: readonly {
        readonly requires: string;
        /** 按 Requires 中的前缀顺序保留各自绑定的命名空间 URI。 */
        readonly requiresNamespaces: readonly string[];
        readonly style: number | undefined;
        readonly c14Style: number | undefined;
    }[];
    readonly fallback: { readonly style: number | undefined } | undefined;
}

function invalidAttribute(tag: XmlStartTag): string | undefined {
    for (const attr of tag.attrs()) {
        if (
            (!attr.namespace && !(tag.name === 'Choice' && attr.name === 'Requires')) ||
            (attr.namespace === MC_NS && attr.name === 'Requires') ||
            (attr.namespace === 'http://www.w3.org/XML/1998/namespace' &&
                (attr.name === 'lang' || attr.name === 'space'))
        ) {
            return `Invalid attribute ${attr.name} on <mc:${tag.name}>`;
        }
    }
    return undefined;
}

export function readStyleAlternatives(
    r: XmlReader,
    tag: XmlStartTag,
    cNs: string,
    path: string,
): ChartStyleAlternatives | undefined {
    if (tag.namespace !== MC_NS || tag.name !== 'AlternateContent') return undefined;
    function invalid(reason: string): never {
        throw new DrawingMlError('INVALID_CHART', `${reason} in ${path}`, { path });
    }

    function isStyle(child: XmlStartTag) {
        return child.name === 'style' && (child.namespace === cNs || child.namespace === C14_NS);
    }

    // chartSpace 中还可能有其他用途的 AlternateContent。确认含样式后才报告容器错误。
    let issue = invalidAttribute(tag);
    let hasStyle = false;
    const choices: ChartStyleAlternatives['choices'][number][] = [];
    let fallback: ChartStyleAlternatives['fallback'];
    r.readChildren((branch) => {
        if (isStyle(branch)) invalid('Unexpected style directly in <mc:AlternateContent>');
        if (branch.namespace !== MC_NS) {
            if (branch.namespace === cNs)
                issue ??= `Unexpected <${branch.name}> in <mc:AlternateContent>`;
            return;
        }
        const isChoice = branch.name === 'Choice';
        if (!isChoice && branch.name !== 'Fallback') {
            issue ??= `Unexpected <mc:${branch.name}> in <mc:AlternateContent>`;
            return;
        }
        issue ??= invalidAttribute(branch);
        if (fallback || (!isChoice && !choices.length)) {
            issue ??= `Duplicate or out-of-order <mc:${branch.name}>`;
        }
        const requires = branch.attr('Requires') ?? '';
        const requiresNamespaces: string[] = [];
        if (isChoice) {
            const prefixes = trimXmlWs(requires);
            if (!prefixes) {
                issue ??= 'Missing Requires on <mc:Choice>';
            } else {
                for (const prefix of prefixes.split(/[\t\n\r ]+/)) {
                    const uri = branch.resolveNamespace(prefix);
                    if (prefix === 'xmlns' || prefix.includes(':') || !uri) {
                        issue ??= `Invalid or unbound prefix ${JSON.stringify(prefix)} in <mc:Choice Requires>`;
                        break;
                    }
                    requiresNamespaces.push(uri);
                }
            }
        }

        let style: number | undefined;
        let c14Style: number | undefined;
        r.readChildren((child) => {
            if (!isStyle(child)) return;
            if (style !== undefined || c14Style !== undefined)
                invalid('Duplicate chart style in one branch');
            hasStyle = true;
            if (child.namespace === cNs) {
                style = readChartUnsignedInt(child, '<c:style>', path, 1, 48);
            } else {
                if (!isChoice) invalid('Unexpected <c14:style> in <mc:Fallback>');
                c14Style = readChartUnsignedInt(child, '<c14:style>', path, 101, 148);
            }
            r.readChildren(() => invalid('Unexpected child of chart style'));
        });
        if (isChoice) choices.push({ requires, requiresNamespaces, style, c14Style });
        else fallback = { style };
    });
    if (!hasStyle) return undefined;
    if (issue) invalid(issue);
    // [MS-ODRAWXML] §2.2.1、§2.7.3.5 要求扩展样式与标准样式配对。
    for (const { c14Style } of choices) {
        if (c14Style !== undefined && fallback?.style !== c14Style - 100) {
            invalid('Missing or mismatched <c:style> fallback for <c14:style>');
        }
    }
    return { choices, fallback };
}
