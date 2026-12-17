import type {
    Fill,
    GradientFill,
    GradientStop,
    GradientType,
    PatternType,
    StyleColor,
} from '../parts/styles/index.js';
import type { FStyleColor } from './color.js';

/**
 * 样式填充。图案属性与渐变互斥，空填充保留省略状态。
 * @public
 */
export interface FFill {
    readonly partModel: Fill;
    readonly patternType: PatternType | undefined;
    readonly fgColor: FStyleColor | undefined;
    readonly bgColor: FStyleColor | undefined;
    readonly gradient: FGradientFill | undefined;
}

/**
 * 渐变填充及按文件顺序排列的色标。
 * @public
 */
export interface FGradientFill {
    readonly partModel: GradientFill;
    readonly type: GradientType | undefined;
    readonly degree: number | undefined;
    readonly left: number | undefined;
    readonly right: number | undefined;
    readonly top: number | undefined;
    readonly bottom: number | undefined;
    readonly stops: readonly FGradientStop[];
}

/**
 * 渐变色标的位置和颜色。
 * @public
 */
export interface FGradientStop {
    readonly partModel: GradientStop;
    readonly position: number;
    readonly color: FStyleColor;
}

export function createFill(fill: Fill, color: (value: StyleColor) => FStyleColor): FFill {
    const { patternFill: pattern, gradientFill: gradient } = fill;
    return {
        partModel: fill,
        patternType: pattern?.patternType,
        fgColor: pattern?.fgColor && color(pattern.fgColor),
        bgColor: pattern?.bgColor && color(pattern.bgColor),
        gradient: gradient && {
            partModel: gradient,
            type: gradient.type,
            degree: gradient.degree,
            left: gradient.left,
            right: gradient.right,
            top: gradient.top,
            bottom: gradient.bottom,
            stops: gradient.stops.map((stop) => ({
                partModel: stop,
                position: stop.position,
                color: color(stop.color),
            })),
        },
    };
}
