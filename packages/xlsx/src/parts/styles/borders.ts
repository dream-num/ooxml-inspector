import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readStyleColor } from './color.js';
import type { StyleColor } from './color.js';

/**
 * 边框线型枚举（`ST_BorderStyle`，ECMA-376 Part 1 §18.18.3）。
 * @public
 */
export type BorderStyle =
    | 'none'
    | 'thin'
    | 'medium'
    | 'dashed'
    | 'dotted'
    | 'thick'
    | 'double'
    | 'hair'
    | 'mediumDashed'
    | 'dashDot'
    | 'mediumDashDot'
    | 'dashDotDot'
    | 'mediumDashDotDot'
    | 'slantDashDot';

/**
 * 单侧边框属性定义（对应 `CT_BorderPr`）。
 * @public
 */
export interface BorderPr {
    readonly style: BorderStyle | undefined;
    readonly color: StyleColor | undefined;
}

/**
 * 边框定义（对应 `<border>`，ECMA-376 Part 1 §18.8.4）。
 * @public
 */
export interface Border {
    readonly diagonalUp: boolean | undefined;
    readonly diagonalDown: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly left: BorderPr | undefined;
    readonly right: BorderPr | undefined;
    readonly start: BorderPr | undefined;
    readonly end: BorderPr | undefined;
    readonly top: BorderPr | undefined;
    readonly bottom: BorderPr | undefined;
    readonly diagonal: BorderPr | undefined;
    readonly vertical: BorderPr | undefined;
    readonly horizontal: BorderPr | undefined;
}

const BORDER_STYLES = new Set<string>([
    'none',
    'thin',
    'medium',
    'dashed',
    'dotted',
    'thick',
    'double',
    'hair',
    'mediumDashed',
    'dashDot',
    'mediumDashDot',
    'dashDotDot',
    'mediumDashDotDot',
    'slantDashDot',
]);

/**
 * 流式读取 `<borders>` 容器节点下的全部 `<border>` 子元素。
 */
export function readBorders(
    r: XmlReader,
    partPath: string,
    ctx?: PartParseContext,
): readonly Border[] {
    const borders: Border[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'border')) {
            return;
        }
        borders.push(readBorder(r, child, partPath, ctx));
    });
    return borders;
}

/**
 * 流式读取单个 `<border>` 元素（供 `<borders>` 与 `<dxf>` 复用）。
 */
export function readBorder(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    ctx?: PartParseContext,
): Border {
    const diagonalUp = parseOptionalBool(tag.attr('diagonalUp'), 'diagonalUp', partPath);
    const diagonalDown = parseOptionalBool(tag.attr('diagonalDown'), 'diagonalDown', partPath);
    const outline = parseOptionalBool(tag.attr('outline'), 'outline', partPath);

    let left: BorderPr | undefined;
    let right: BorderPr | undefined;
    let start: BorderPr | undefined;
    let end: BorderPr | undefined;
    let top: BorderPr | undefined;
    let bottom: BorderPr | undefined;
    let diagonal: BorderPr | undefined;
    let vertical: BorderPr | undefined;
    let horizontal: BorderPr | undefined;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        switch (child.name) {
            case 'left':
                assertNotDuplicate(left, 'left', partPath);
                left = readBorderPr(r, child, partPath, ctx);
                break;
            case 'right':
                assertNotDuplicate(right, 'right', partPath);
                right = readBorderPr(r, child, partPath, ctx);
                break;
            case 'start':
                assertNotDuplicate(start, 'start', partPath);
                start = readBorderPr(r, child, partPath, ctx);
                break;
            case 'end':
                assertNotDuplicate(end, 'end', partPath);
                end = readBorderPr(r, child, partPath, ctx);
                break;
            case 'top':
                assertNotDuplicate(top, 'top', partPath);
                top = readBorderPr(r, child, partPath, ctx);
                break;
            case 'bottom':
                assertNotDuplicate(bottom, 'bottom', partPath);
                bottom = readBorderPr(r, child, partPath, ctx);
                break;
            case 'diagonal':
                assertNotDuplicate(diagonal, 'diagonal', partPath);
                diagonal = readBorderPr(r, child, partPath, ctx);
                break;
            case 'vertical':
                assertNotDuplicate(vertical, 'vertical', partPath);
                vertical = readBorderPr(r, child, partPath, ctx);
                break;
            case 'horizontal':
                assertNotDuplicate(horizontal, 'horizontal', partPath);
                horizontal = readBorderPr(r, child, partPath, ctx);
                break;
        }
    });

    return {
        diagonalUp,
        diagonalDown,
        outline,
        left,
        right,
        start,
        end,
        top,
        bottom,
        diagonal,
        vertical,
        horizontal,
    };
}

function readBorderPr(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    ctx?: PartParseContext,
): BorderPr {
    const rawStyle = tag.attr('style');
    let style: BorderStyle | undefined;
    if (rawStyle !== undefined) {
        if (!BORDER_STYLES.has(rawStyle)) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid style ${JSON.stringify(rawStyle)} on <${tag.name}> in ${partPath}`,
                { path: partPath },
            );
        }
        style = rawStyle as BorderStyle;
    }

    let color: StyleColor | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'color')) {
            return;
        }
        if (color !== undefined) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Duplicate <color> inside <${tag.name}> in ${partPath}`,
                { path: partPath },
            );
        }
        color = readStyleColor(child, partPath, 'INVALID_STYLES', undefined, ctx);
    });

    return { style, color };
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <border> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function assertNotDuplicate(current: unknown, tagName: string, partPath: string): void {
    if (current !== undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Duplicate <${tagName}> element inside <border> in ${partPath}`,
            { path: partPath },
        );
    }
}
