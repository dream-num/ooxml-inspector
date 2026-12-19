import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';

import { EMPTY_DIAGNOSTICS } from './common/diagnostics.js';
import { readDrawingExtLst } from './common/ext-lst.js';
import type { DrawingExtension } from './common/ext-lst.js';
import { CHART_STYLE_NS, DRAWINGML_MAIN_NS, createLazyXmlDocument } from './common/namespace.js';
import type { DrawingMlPartModel } from './common/namespace.js';
import { parseUnsignedInt } from './common/values.js';
import { DrawingMlError } from './errors.js';
import { isDrawingColorTag, readColorTransforms, readDrawingColorElement } from './main/color.js';
import type { DrawingColor, DrawingColorTransform } from './main/color.js';

/** 一次配色变换，空的 variation 也占一个位置。 @public */
export interface ChartColorStyleVariation {
    readonly transforms: readonly DrawingColorTransform[];
}

/** 图表配色部件（MS-ODRAWXML §2.8.3.2），不展开或应用变体。 @public */
export interface ChartColorStylePart extends DrawingMlPartModel {
    /** ST_ColorStyleMethod 还允许枚举之外的字符串。 */
    readonly meth: string;
    readonly id: number | undefined;
    readonly colors: readonly DrawingColor[];
    readonly variations: readonly ChartColorStyleVariation[];
    readonly extLst: readonly DrawingExtension[];
}

/** 按声明顺序读取图表的基本颜色、变体和扩展。 @public */
export function parseChartColorStylePart(part: Part): ChartColorStylePart {
    const path = part.path;
    const bytes = part.bytes();
    const colors: DrawingColor[] = [];
    const variations: ChartColorStyleVariation[] = [];
    let extLst: readonly DrawingExtension[] | undefined;

    function invalid(reason: string): never {
        throw new DrawingMlError('INVALID_CHART', `${reason} in ${path}`, { path });
    }

    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.namespace !== CHART_STYLE_NS || root.name !== 'colorStyle') {
            invalid('Expected <cs:colorStyle> root');
        }
        const meth = root.attr('meth') ?? invalid('Missing meth on <cs:colorStyle>');
        const rawId = root.attr('id');
        const id =
            rawId === undefined
                ? undefined
                : parseUnsignedInt(rawId, '<cs:colorStyle id>', 'INVALID_CHART', path);

        // §5.15 的颜色、变换和扩展条目均引用 DrawingML Main 命名空间。
        r.readChildren((child) => {
            if (child.namespace !== CHART_STYLE_NS && child.namespace !== DRAWINGML_MAIN_NS) return;
            if (extLst !== undefined) invalid(`Unexpected <${child.name}> after <cs:extLst>`);
            if (isDrawingColorTag(child, DRAWINGML_MAIN_NS)) {
                if (variations.length) invalid('Unexpected color after <cs:variation>');
                colors.push(
                    readDrawingColorElement(r, child, DRAWINGML_MAIN_NS, 'INVALID_CHART', path),
                );
                return;
            }
            if (child.namespace !== CHART_STYLE_NS || !colors.length) {
                invalid(`Unexpected <${child.name}> in <cs:colorStyle>`);
            }
            if (child.name === 'variation') {
                const transforms = readColorTransforms(
                    r,
                    DRAWINGML_MAIN_NS,
                    false,
                    'INVALID_CHART',
                    path,
                    CHART_STYLE_NS,
                );
                variations.push({ transforms });
            } else if (child.name === 'extLst') {
                extLst = readDrawingExtLst(
                    r,
                    DRAWINGML_MAIN_NS,
                    true,
                    'INVALID_CHART',
                    path,
                    undefined,
                    CHART_STYLE_NS,
                );
            } else {
                invalid(`Unexpected <${child.name}> in <cs:colorStyle>`);
            }
        });
        if (colors.length === 0) invalid('Missing required color in <cs:colorStyle>');
        return {
            path,
            rawPart: part,
            diagnostics: EMPTY_DIAGNOSTICS,
            xmlDocument: createLazyXmlDocument(bytes),
            meth,
            id,
            colors,
            variations,
            extLst: extLst ?? [],
        };
    });
}
