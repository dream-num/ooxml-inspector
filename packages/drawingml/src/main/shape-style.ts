import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { matchesNamespace } from '../common/namespace.js';
import { parseUnsignedInt, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readOptionalDrawingColor } from './color.js';
import type { DrawingColor } from './color.js';

/**
 * 样式矩阵引用（`CT_StyleMatrixReference`）。
 * @public
 */
export interface DrawingStyleMatrixReference {
    readonly idx: number;
    readonly color: DrawingColor | undefined;
}

/**
 * 主题字体引用（`CT_FontReference`）。
 * @public
 */
export interface DrawingFontReference {
    readonly idx: 'major' | 'minor' | 'none';
    readonly color: DrawingColor | undefined;
}

/**
 * 形状样式（`CT_ShapeStyle`）。索引和颜色均按原声明保留。
 * @public
 */
export interface DrawingShapeStyle {
    readonly lnRef: DrawingStyleMatrixReference;
    readonly fillRef: DrawingStyleMatrixReference;
    readonly effectRef: DrawingStyleMatrixReference;
    readonly fontRef: DrawingFontReference;
}

/**
 * 从当前宿主的 `style` 元素读取四项样式引用（ECMA-376 Part 1 附录 A.4.1，`CT_ShapeStyle`）。
 * @public
 */
export function readDrawingShapeStyle(
    r: XmlReader,
    namespaces: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingShapeStyle {
    function invalid(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in <style> in ${partPath}`, {
            path: partPath,
        });
    }
    function readIndex(tag: XmlStartTag): string {
        const raw = tag.attr('idx');
        if (raw === undefined) invalid(`Missing required idx on <a:${tag.name}>`);
        return raw;
    }
    function readColor(tag: XmlStartTag, dmlNs: string) {
        return readOptionalDrawingColor(r, dmlNs, `a:${tag.name}`, errorCode, partPath);
    }
    function readMatrixRef(tag: XmlStartTag, dmlNs: string): DrawingStyleMatrixReference {
        const idx = parseUnsignedInt(readIndex(tag), `<a:${tag.name} idx>`, errorCode, partPath);
        return { idx, color: readColor(tag, dmlNs) };
    }
    let lnRef: DrawingStyleMatrixReference | undefined;
    let fillRef: DrawingStyleMatrixReference | undefined;
    let effectRef: DrawingStyleMatrixReference | undefined;
    let fontRef: DrawingFontReference | undefined;
    r.readChildren((child) => {
        const dmlNs = child.namespace;
        if (!matchesNamespace(dmlNs, namespaces)) return;
        if (child.name === 'lnRef' && lnRef === undefined) {
            lnRef = readMatrixRef(child, dmlNs);
        } else if (child.name === 'fillRef' && lnRef !== undefined && fillRef === undefined) {
            fillRef = readMatrixRef(child, dmlNs);
        } else if (child.name === 'effectRef' && fillRef !== undefined && effectRef === undefined) {
            effectRef = readMatrixRef(child, dmlNs);
        } else if (child.name === 'fontRef' && effectRef !== undefined && fontRef === undefined) {
            const idx = trimXmlWs(readIndex(child));
            if (idx !== 'major' && idx !== 'minor' && idx !== 'none') {
                invalid(`Invalid idx ${JSON.stringify(idx)} on <a:fontRef>`);
            }
            fontRef = { idx, color: readColor(child, dmlNs) };
        } else {
            invalid(`Unexpected or out-of-order <a:${child.name}>`);
        }
    });
    if (!lnRef || !fillRef || !effectRef || !fontRef) {
        invalid('Expected lnRef, fillRef, effectRef and fontRef');
    }
    return { lnRef, fillRef, effectRef, fontRef };
}
