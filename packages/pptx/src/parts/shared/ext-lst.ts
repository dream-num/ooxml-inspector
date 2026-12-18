import type { XmlNode, XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { trimXmlWs } from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import type { PptxErrorCode } from '../../errors.js';

/**
 * 尚未强类型建模的通用 PresentationML 扩展条目（`<p:ext uri="...">`），保留原始 `uri` 与命名空间完备的 `XmlNode`。
 * @public
 */
export interface UnknownExtension {
    readonly type: 'unknown';
    readonly uri: string;
    readonly node: XmlNode;
}

/**
 * 流式读取 `<p:extLst>` 内的 `<p:ext>` 列表（`CT_ExtensionList` / `CT_Extension`）：
 * 按 `pml.xsd` 要求 `<ext>` 必须声明 `uri` 属性（`xsd:token`），缺失时立即抛出类型化错误。
 */
export function readExtLst<T = never>(
    r: XmlReader,
    expectedNs: string,
    errorCode: PptxErrorCode,
    partPath: string,
    parseKnown?: (r: XmlReader, tag: XmlStartTag, uri: string) => T | undefined,
): readonly (T | UnknownExtension)[] {
    const list: Array<T | UnknownExtension> = [];
    r.readChildren((child) => {
        if (child.namespace !== expectedNs) {
            return;
        }
        if (child.name !== 'ext') {
            throw new PptxError(
                errorCode,
                `Unexpected element <${child.name}> inside <extLst> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawUri = child.attr('uri');
        if (rawUri === undefined) {
            throw new PptxError(
                errorCode,
                `Missing required attribute "uri" on <ext> in ${partPath}`,
                { path: partPath },
            );
        }
        const uri = trimXmlWs(rawUri);
        if (parseKnown !== undefined) {
            const known = parseKnown(r, child, uri);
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
