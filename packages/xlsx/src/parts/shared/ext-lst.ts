import type { XmlNode, XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

/**
 * 尚未强类型建模的通用 OOXML 扩展条目（`<ext uri="...">`），保留原始 `uri` 与命名空间完备的 `XmlNode`。
 * @public
 */
export interface UnknownExtension {
    readonly type: 'unknown';
    readonly uri: string | undefined;
    readonly node: XmlNode;
}

/**
 * 流式读取 `<extLst>` 内的 `<ext>` 列表：
 * - 若提供 `parseKnown` 且其识别该 `<ext>`（消费游标并返回强类型对象），则直接收录强类型结果；
 * - 对已消费的非常规替代分支返回 null，原文留给所属 Part 的 XML Tree；
 * - 未消费时返回 undefined，回退调用 `r.readNode()` 构建独立 `XmlNode`，以 {@link UnknownExtension} 无损保留。
 */
export function readExtLst<T = never>(
    r: XmlReader,
    matchExtNs: (ns: string | undefined) => boolean,
    errorCode: XlsxErrorCode,
    partPath: string,
    parseKnown?: (r: XmlReader, tag: XmlStartTag, uri: string | undefined) => T | null | undefined,
): readonly (T | UnknownExtension)[] {
    const list: Array<T | UnknownExtension> = [];
    r.readChildren((child) => {
        if (!matchExtNs(child.namespace)) {
            return;
        }
        if (child.name !== 'ext') {
            throw new XlsxError(
                errorCode,
                `Unexpected element <${child.name}> inside <extLst> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawUri = child.attr('uri');
        const uri = rawUri !== undefined ? trimXmlWs(rawUri) : undefined;
        if (parseKnown !== undefined) {
            const known = parseKnown(r, child, uri);
            if (known === null) return;
            if (known !== undefined) {
                list.push(known);
                return;
            }
        }
        list.push({
            type: 'unknown',
            uri,
            node: r.readNode(),
        });
    });
    return list;
}

// 行和单元格通常不含扩展，复用只读空列表，避免逐格分配。
const EMPTY_EXTENSIONS: readonly UnknownExtension[] = Object.freeze([]);

/** 读取 SpreadsheetML 子元素和末尾单个 extLst。由宿主提供已知扩展读取器。 */
export function readWithExtLst<T = never>(
    r: XmlReader,
    path: string,
    code: XlsxErrorCode,
    parent: XmlStartTag,
    visit?: (tag: XmlStartTag) => void,
    parseKnown?: (r: XmlReader, tag: XmlStartTag, uri: string | undefined) => T | null | undefined,
): readonly (T | UnknownExtension)[] {
    let extLst: readonly (T | UnknownExtension)[] | undefined;
    r.readChildren((child) => {
        if (child.namespace !== parent.namespace) return;
        if (extLst !== undefined)
            throw new XlsxError(
                code,
                `Unexpected <${child.name}> after <extLst> in <${parent.name}> in ${path}`,
                { path },
            );
        if (child.name === 'extLst')
            extLst = readExtLst(r, (ns) => ns === parent.namespace, code, path, parseKnown);
        else visit?.(child);
    });
    return extLst ?? EMPTY_EXTENSIONS;
}

export function readExtensionChild<T>(
    r: XmlReader,
    namespace: string,
    name: string,
    path: string,
    read: (child: XmlStartTag) => T,
    code: XlsxErrorCode,
): T {
    const invalid = (path: string, reason: string) =>
        new XlsxError(code, `${reason} in ${path}`, { path });
    let result: T | undefined;
    r.readChildren((child) => {
        if (result !== undefined || child.namespace !== namespace || child.name !== name) {
            throw invalid(path, `Expected exactly one <${name}> in ${namespace}`);
        }
        result = read(child);
    });
    if (result === undefined) throw invalid(path, `Missing <${name}> in ${namespace}`);
    return result;
}
