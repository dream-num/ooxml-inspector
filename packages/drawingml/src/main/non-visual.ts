import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { UnknownDrawingExtension } from '../common/ext-lst.js';
import { matchesNamespace } from '../common/namespace.js';
import { parseGuid, parseUnsignedInt, parseXmlBoolean } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readDrawingHyperlink } from './hyperlink.js';
import type { DrawingHyperlink } from './hyperlink.js';

const CREATION_ID_URI = '{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}';
const A16_NS = 'http://schemas.microsoft.com/office/drawing/2014/main';

/**
 * `a16:creationId` 的标识属性可省略（[MS-ODRAWXML] §2.25.3.2）。
 * @public
 */
export interface DrawingCreationIdExtension {
    readonly type: 'creationId';
    readonly uri: string;
    readonly id: string | undefined;
}

/**
 * `cNvPr` 非视觉属性中的扩展条目。
 * @public
 */
export type DrawingNonVisualExtension = DrawingCreationIdExtension | UnknownDrawingExtension;

/**
 * 非视觉图形属性（`CT_NonVisualDrawingProps` / `cNvPr`，ECMA-376 Part 1 §20.1.2.2.8）。
 * @public
 */
export interface DrawingNonVisualProps {
    readonly id: number;
    readonly name: string;
    readonly descr: string | undefined;
    readonly hidden: boolean | undefined;
    readonly title: string | undefined;
    readonly hlinkClick: DrawingHyperlink | undefined;
    readonly hlinkHover: DrawingHyperlink | undefined;
    readonly extLst: readonly DrawingNonVisualExtension[];
}

/**
 * 从当前 `cNvPr` 开始标签读取非视觉属性并消费子树。子元素按宿主允许的命名空间匹配。
 * @public
 */
export function readNonVisualDrawingProps(
    r: XmlReader,
    tag: XmlStartTag,
    namespaces: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingNonVisualProps {
    const rawId = tag.attr('id');
    const name = tag.attr('name');
    if (rawId === undefined || name === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required id/name attribute on <cNvPr> in ${partPath}`,
            { path: partPath },
        );
    }
    const id = parseUnsignedInt(rawId, '<cNvPr id>', errorCode, partPath);
    const rawHidden = tag.attr('hidden');
    const hidden =
        rawHidden !== undefined
            ? parseXmlBoolean(rawHidden, '<cNvPr hidden>', errorCode, partPath)
            : undefined;
    let hlinkClick: DrawingHyperlink | undefined;
    let hlinkHover: DrawingHyperlink | undefined;
    let extLst: readonly DrawingNonVisualExtension[] = [];
    // CT_NonVisualDrawingProps：hlinkClick?、hlinkHover?、extLst?。
    let stage = 0;
    r.readChildren((child) => {
        const dmlNs = child.namespace;
        if (!matchesNamespace(dmlNs, namespaces)) return;
        if (child.name === 'hlinkClick' && stage === 0) {
            hlinkClick = readDrawingHyperlink(r, child, dmlNs, errorCode, partPath);
            stage = 1;
            return;
        }
        if (child.name === 'hlinkHover' && stage < 2) {
            hlinkHover = readDrawingHyperlink(r, child, dmlNs, errorCode, partPath);
            stage = 2;
            return;
        }
        if (child.name === 'extLst' && stage < 3) {
            stage = 3;
            extLst = readDrawingExtLst<DrawingCreationIdExtension>(
                r,
                dmlNs,
                true,
                errorCode,
                partPath,
                (uri) =>
                    uri.toUpperCase() === CREATION_ID_URI
                        ? readCreationId(r, uri, errorCode, partPath)
                        : undefined,
            );
            return;
        }
        throw new DrawingMlError(
            errorCode,
            `Unexpected or out-of-order <a:${child.name}> in <cNvPr> in ${partPath}`,
            { path: partPath },
        );
    });
    return {
        id,
        name,
        descr: tag.attr('descr'),
        hidden,
        title: tag.attr('title'),
        hlinkClick,
        hlinkHover,
        extLst,
    };
}

function readCreationId(
    r: XmlReader,
    uri: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingCreationIdExtension {
    function invalid(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in ${partPath}`, { path: partPath });
    }
    let result: DrawingCreationIdExtension | undefined;
    r.readChildren((child) => {
        if (result !== undefined || child.namespace !== A16_NS || child.name !== 'creationId') {
            invalid('Expected a single <a16:creationId> in <a:ext>');
        }
        const raw = child.attr('id');
        const id =
            raw === undefined ? undefined : parseGuid(raw, '<a16:creationId>', errorCode, partPath);
        r.readChildren(() => invalid('Unexpected child of <a16:creationId>'));
        result = { type: 'creationId', uri, id };
    });
    if (result === undefined) invalid('Missing <a16:creationId> in <a:ext>');
    return result;
}
