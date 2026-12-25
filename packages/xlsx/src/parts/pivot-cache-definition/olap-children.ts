import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, X15, isSpreadsheetNs } from '../../common/namespace.js';
import { MC_NS } from '../shared/mce.js';
import { cacheUint, invalid, optionalAttr } from '../shared/pivot-cache-attributes.js';

// 元组和计算成员的嵌套列表只检查直接项。替代分支保留在部件 XML Tree。
export function children(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    visit: (child: XmlStartTag) => void,
) {
    let alternate = false;
    r.readChildren((child) => {
        if (child.namespace === tag.namespace) visit(child);
        else if (child.namespace === MC_NS && child.name === 'AlternateContent') alternate = true;
        else if (
            isSpreadsheetNs(child.namespace) ||
            child.namespace === X14 ||
            child.namespace === X15
        )
            throw invalid(path, `Unexpected namespace on <${child.name}> in <${tag.name}>`);
    });
    return alternate;
}
export function sequence<T>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    name: string | undefined,
    read: (child: XmlStartTag) => T,
    allowEmpty = false,
) {
    const items: T[] = [];
    const alternate = children(r, tag, path, (child) => {
        if (name !== undefined && child.name !== name)
            throw invalid(path, `Unexpected <${child.name}> in <${tag.name}>`);
        items.push(read(child));
    });
    if (!items.length && !alternate && !allowEmpty) throw invalid(path, `Empty <${tag.name}>`);
    return { items, alternate };
}
export function counted<T>(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    name: string | undefined,
    read: (child: XmlStartTag) => T,
    allowEmpty = false,
) {
    const count = optionalAttr(tag, path)('count', cacheUint);
    const { items } = sequence(r, tag, path, name, read, allowEmpty);
    return { count, items };
}
