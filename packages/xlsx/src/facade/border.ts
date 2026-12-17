import type { Border, BorderPr, BorderStyle, StyleColor } from '../parts/styles/index.js';
import type { FStyleColor } from './color.js';

/**
 * 样式边框。物理边、逻辑边、内部线和对角线分别保留原始声明。
 * @public
 */
export interface FBorder {
    readonly partModel: Border;
    readonly left: FBorderSide | undefined;
    readonly right: FBorderSide | undefined;
    readonly start: FBorderSide | undefined;
    readonly end: FBorderSide | undefined;
    readonly top: FBorderSide | undefined;
    readonly bottom: FBorderSide | undefined;
    readonly diagonal: FBorderSide | undefined;
    readonly vertical: FBorderSide | undefined;
    readonly horizontal: FBorderSide | undefined;
    readonly diagonalUp: boolean | undefined;
    readonly diagonalDown: boolean | undefined;
    readonly outline: boolean | undefined;
}

/**
 * 单侧边框。显式空节点也有对应对象。
 * @public
 */
export interface FBorderSide {
    readonly partModel: BorderPr;
    readonly style: BorderStyle | undefined;
    readonly color: FStyleColor | undefined;
    /** 已声明 none 以外的线型。仅判断本侧声明，不计算最终可见性。 */
    readonly hasLine: boolean;
}

export function createBorder(border: Border, color: (value: StyleColor) => FStyleColor): FBorder {
    function side(value: BorderPr | undefined): FBorderSide | undefined {
        if (!value) return undefined;
        return {
            partModel: value,
            style: value.style,
            color: value.color && color(value.color),
            hasLine: value.style !== undefined && value.style !== 'none',
        };
    }
    return {
        partModel: border,
        left: side(border.left),
        right: side(border.right),
        start: side(border.start),
        end: side(border.end),
        top: side(border.top),
        bottom: side(border.bottom),
        diagonal: side(border.diagonal),
        vertical: side(border.vertical),
        horizontal: side(border.horizontal),
        diagonalUp: border.diagonalUp,
        diagonalDown: border.diagonalDown,
        outline: border.outline,
    };
}
