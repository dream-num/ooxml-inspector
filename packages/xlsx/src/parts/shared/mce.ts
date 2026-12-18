import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError, type XlsxErrorCode } from '../../errors.js';

export const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

function checkBranchAttributes(tag: XmlStartTag, path: string, code: XlsxErrorCode): void {
    for (const attr of tag.attrs()) {
        if (
            (!attr.namespace && !(tag.name === 'Choice' && attr.name === 'Requires')) ||
            (attr.namespace === MC_NS && attr.name === 'Requires') ||
            (attr.namespace === 'http://www.w3.org/XML/1998/namespace' &&
                (attr.name === 'lang' || attr.name === 'space'))
        ) {
            throw new XlsxError(
                code,
                `Invalid attribute ${attr.name} on <mc:${tag.name}> in ${path}`,
                { path },
            );
        }
    }
}

function resolveChoiceRequires(
    branch: XmlStartTag,
    requires: string | undefined,
    path: string,
    code: XlsxErrorCode,
): readonly string[] {
    const trimmed = requires === undefined ? '' : trimXmlWs(requires);
    if (!trimmed) {
        throw new XlsxError(code, `Missing Requires on <mc:Choice> in ${path}`, {
            path,
        });
    }
    const namespaces: string[] = [];
    for (const prefix of trimmed.split(/[\t\n\r ]+/)) {
        if (prefix === 'xmlns' || prefix.includes(':')) {
            throw new XlsxError(
                code,
                `Invalid prefix ${JSON.stringify(prefix)} in <mc:Choice Requires> in ${path}`,
                { path },
            );
        }
        const uri = branch.resolveNamespace(prefix);
        if (uri === undefined) {
            throw new XlsxError(
                code,
                `Unbound namespace prefix ${JSON.stringify(prefix)} in <mc:Choice Requires> in ${path}`,
                { path },
            );
        }
        namespaces.push(uri);
    }
    return namespaces;
}

// 校验分支外壳，宿主分别读取 Choice 和 Fallback 的内容。
export function readAlternatives<C extends object, F extends object>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: XlsxErrorCode,
    isHost: (ns: string | undefined) => boolean,
    readChoice: () => C,
    readFallback: () => F,
) {
    checkBranchAttributes(tag, path, code);
    const choices: (C & { requires: string; requiresNamespaces: readonly string[] })[] = [];
    let fallback: F | undefined;
    r.readChildren((branch) => {
        if (branch.namespace !== MC_NS) {
            if (isHost(branch.namespace))
                throw new XlsxError(
                    code,
                    `Unexpected <${branch.name}> in mc:AlternateContent in ${path}`,
                    { path },
                );
            return;
        }
        checkBranchAttributes(branch, path, code);
        if (branch.name === 'Choice' && !fallback) {
            const requires = branch.attr('Requires') ?? '';
            const requiresNamespaces = resolveChoiceRequires(branch, requires, path, code);
            choices.push({ requires, requiresNamespaces, ...readChoice() });
        } else if (branch.name === 'Fallback' && choices.length && !fallback) {
            fallback = readFallback();
        } else throw new XlsxError(code, `Unexpected mc:${branch.name} in ${path}`, { path });
    });
    if (!choices.length) throw new XlsxError(code, `Missing mc:Choice in ${path}`, { path });
    return { choices, fallback };
}
