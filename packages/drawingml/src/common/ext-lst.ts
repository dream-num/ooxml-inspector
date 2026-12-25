import type { XmlNode, XmlReader } from '@ooxml-inspector/xml';

import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { matchesNamespace } from './namespace.js';
import { trimXmlWs } from './values.js';

/**
 * 尚未强类型建模的通用 OOXML 扩展条目（`<ext uri="...">`），保留原始 `uri` 与命名空间完备的 `XmlNode`。
 * @public
 */
export interface UnknownDrawingExtension {
    readonly type: 'unknown';
    readonly uri: string | undefined;
    readonly node: XmlNode;
}

/**
 * DrawingML `<extLst>` 扩展条目联合类型。
 * @public
 */
export type DrawingExtension = UnknownDrawingExtension;

/**
 * 流式读取 `<extLst>` 内的 `<ext>` 列表：
 * - `requireUri = true` 对应 `CT_OfficeArtExtensionList`（`dml-main.xsd` 要求 `uri` 必填）；
 * - `requireUri = false` 对应 `CT_ExtensionList`（`dml-chart.xsd` 中 `uri` 可选）。
 * @public
 */
export function readDrawingExtLst<T = never>(
    r: XmlReader,
    extNs: string | readonly string[],
    requireUri: boolean,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    // 未识别的 URI 返回 undefined 并保持游标不动，由此处保留整个 ext 节点。
    readKnown?: (uri: string) => T | undefined,
    containerNs = extNs,
): readonly (DrawingExtension | T)[] {
    const list: (DrawingExtension | T)[] = [];
    r.readChildren((child) => {
        if (!matchesNamespace(child.namespace, extNs)) {
            if (matchesNamespace(child.namespace, containerNs)) {
                throw new DrawingMlError(
                    errorCode,
                    `Unexpected <${child.name}> in extLst in ${partPath}`,
                    { path: partPath },
                );
            }
            return;
        }
        if (child.name !== 'ext') {
            throw new DrawingMlError(
                errorCode,
                `Unexpected element <${child.name}> inside <extLst> in ${partPath}`,
                { path: partPath },
            );
        }
        const rawUri = child.attr('uri');
        const uri = rawUri !== undefined ? trimXmlWs(rawUri) : undefined;
        if (requireUri && uri === undefined) {
            throw new DrawingMlError(
                errorCode,
                `Missing required uri attribute on <ext> in <extLst> in ${partPath}`,
                { path: partPath },
            );
        }
        const known = uri === undefined ? undefined : readKnown?.(uri);
        list.push(
            known ?? {
                type: 'unknown',
                uri,
                node: r.readNode(),
            },
        );
    });
    return list;
}
