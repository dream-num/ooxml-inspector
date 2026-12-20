import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { MC_NS } from '../shared/mce.js';
import { readStyleColor } from './color.js';
import type { StyleColor } from './color.js';

/**
 * 图案填充样式枚举（`ST_PatternType`，ECMA-376 Part 1 §18.18.55）。
 * @public
 */
export type PatternType =
    | 'none'
    | 'solid'
    | 'mediumGray'
    | 'darkGray'
    | 'lightGray'
    | 'darkHorizontal'
    | 'darkVertical'
    | 'darkDown'
    | 'darkUp'
    | 'darkGrid'
    | 'darkTrellis'
    | 'lightHorizontal'
    | 'lightVertical'
    | 'lightDown'
    | 'lightUp'
    | 'lightGrid'
    | 'lightTrellis'
    | 'gray125'
    | 'gray0625';

/**
 * 图案填充定义（对应 `<patternFill>`，ECMA-376 Part 1 §18.8.32）。
 * @public
 */
export interface PatternFill {
    readonly patternType: PatternType | undefined;
    readonly fgColor: StyleColor | undefined;
    readonly bgColor: StyleColor | undefined;
}

/**
 * 渐变填充类型枚举（`ST_GradientType`，ECMA-376 Part 1 §18.18.37）。
 * @public
 */
export type GradientType = 'linear' | 'path';

/**
 * 渐变色标节点（对应 `<stop>`，ECMA-376 Part 1 §18.8.38）。
 * @public
 */
export interface GradientStop {
    readonly position: number;
    readonly color: StyleColor;
}

/**
 * 渐变填充定义（对应 `<gradientFill>`，ECMA-376 Part 1 §18.8.24）。
 * @public
 */
export interface GradientFill {
    readonly type: GradientType | undefined;
    readonly degree: number | undefined;
    readonly left: number | undefined;
    readonly right: number | undefined;
    readonly top: number | undefined;
    readonly bottom: number | undefined;
    readonly stops: readonly GradientStop[];
}

/**
 * 填充定义（对应 `<fill>`，ECMA-376 Part 1 §18.8.20）。
 * @public
 */
export interface Fill {
    readonly patternFill: PatternFill | undefined;
    readonly gradientFill: GradientFill | undefined;
}

const PATTERN_TYPES = new Set<string>([
    'none',
    'solid',
    'mediumGray',
    'darkGray',
    'lightGray',
    'darkHorizontal',
    'darkVertical',
    'darkDown',
    'darkUp',
    'darkGrid',
    'darkTrellis',
    'lightHorizontal',
    'lightVertical',
    'lightDown',
    'lightUp',
    'lightGrid',
    'lightTrellis',
    'gray125',
    'gray0625',
]);

const GRADIENT_TYPES = new Set<string>(['linear', 'path']);

/**
 * 流式读取 `<fills>` 容器节点下的全部 `<fill>` 子元素。
 */
export function readFills(r: XmlReader, partPath: string, ctx?: PartParseContext): readonly Fill[] {
    const fills: Fill[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'fill')) {
            return;
        }
        fills.push(readFill(r, partPath, ctx));
    });
    return fills;
}

/**
 * 流式读取单个 `<fill>` 元素（供 `<fills>` 与 `<dxf>` 复用）。
 */
export function readFill(
    r: XmlReader,
    partPath: string,
    ctx?: PartParseContext,
    skipAlternateStops = false,
): Fill {
    let patternFill: PatternFill | undefined;
    let gradientFill: GradientFill | undefined;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        switch (child.name) {
            case 'patternFill':
                if (patternFill !== undefined || gradientFill !== undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Multiple fill children inside <fill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                patternFill = readPatternFill(r, child, partPath, ctx);
                break;
            case 'gradientFill':
                if (patternFill !== undefined || gradientFill !== undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Multiple fill children inside <fill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                gradientFill = readGradientFill(r, child, partPath, ctx, skipAlternateStops);
                break;
        }
    });

    return { patternFill, gradientFill };
}

function readPatternFill(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    ctx?: PartParseContext,
): PatternFill {
    const rawPatternType = tag.attr('patternType');
    let patternType: PatternType | undefined;
    if (rawPatternType !== undefined) {
        if (!PATTERN_TYPES.has(rawPatternType)) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid patternType ${JSON.stringify(rawPatternType)} on <patternFill> in ${partPath}`,
                { path: partPath },
            );
        }
        patternType = rawPatternType as PatternType;
    }

    let fgColor: StyleColor | undefined;
    let bgColor: StyleColor | undefined;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        switch (child.name) {
            case 'fgColor':
                if (fgColor !== undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Duplicate <fgColor> inside <patternFill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (bgColor !== undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Invalid element order: <fgColor> must precede <bgColor> inside <patternFill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                fgColor = readStyleColor(child, partPath, 'INVALID_STYLES', undefined, ctx);
                break;
            case 'bgColor':
                if (bgColor !== undefined) {
                    throw new XlsxError(
                        'INVALID_STYLES',
                        `Duplicate <bgColor> inside <patternFill> in ${partPath}`,
                        { path: partPath },
                    );
                }
                bgColor = readStyleColor(child, partPath, 'INVALID_STYLES', undefined, ctx);
                break;
        }
    });

    return { patternType, fgColor, bgColor };
}

function readGradientFill(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    ctx: PartParseContext | undefined,
    skipAlternateStops: boolean,
): GradientFill {
    const rawType = tag.attr('type');
    let type: GradientType | undefined;
    if (rawType !== undefined) {
        if (!GRADIENT_TYPES.has(rawType)) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid type ${JSON.stringify(rawType)} on <gradientFill> in ${partPath}`,
                { path: partPath },
            );
        }
        type = rawType as GradientType;
    }

    const degree = parseOptionalDouble(tag.attr('degree'), 'degree', partPath);
    const left = parseOptionalDouble(tag.attr('left'), 'left', partPath);
    const right = parseOptionalDouble(tag.attr('right'), 'right', partPath);
    const top = parseOptionalDouble(tag.attr('top'), 'top', partPath);
    const bottom = parseOptionalDouble(tag.attr('bottom'), 'bottom', partPath);

    const stops: GradientStop[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'stop')) {
            return;
        }
        const stop = readGradientStop(r, child, partPath, ctx, skipAlternateStops);
        if (stop) stops.push(stop);
    });

    return { type, degree, left, right, top, bottom, stops };
}

function readGradientStop(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    ctx: PartParseContext | undefined,
    skipAlternateStops: boolean,
): GradientStop | undefined {
    const rawPosition = tag.attr('position');
    const position = rawPosition !== undefined ? parseXmlDouble(rawPosition) : undefined;
    if (position === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid or missing position ${JSON.stringify(rawPosition)} on <stop> in ${partPath}`,
            { path: partPath },
        );
    }

    let color: StyleColor | undefined;
    let hasAlternate = false;
    r.readChildren((child) => {
        if (child.namespace === MC_NS && child.name === 'AlternateContent') hasAlternate = true;
        if (!isSpreadsheetTag(child, 'color')) {
            return;
        }
        if (color !== undefined) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Duplicate <color> inside <stop> in ${partPath}`,
                { path: partPath },
            );
        }
        color = readStyleColor(child, partPath, 'INVALID_STYLES', undefined, ctx);
    });

    if (color === undefined) {
        // 富值宿主不选择替代颜色，未能完整建模的色标由部件 XML Tree 保留。
        if (skipAlternateStops && hasAlternate) return undefined;
        throw new XlsxError(
            'INVALID_STYLES',
            `Missing required <color> inside <stop> in ${partPath}`,
            {
                path: partPath,
            },
        );
    }

    return { position, color };
}

function parseOptionalDouble(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlDouble(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <gradientFill> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
