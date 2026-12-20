import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import type { PartParseContext } from '../common/diagnostics.js';
import { type DrawingExtension, readDrawingExtLst } from '../common/ext-lst.js';
import { DrawingMlError } from '../errors.js';
import { type DrawingShapeProperties, readDrawingShapeProperties } from './shape-props.js';
import { type DrawingShapeStyle, readDrawingShapeStyle } from './shape-style.js';
import { type DrawingTextBodyPr, readBodyPr } from './text-body-properties.js';
import { type DrawingTextListStyle, readDrawingTextListStyle } from './text-body.js';

/** 主题中的单项对象默认定义，不展开样式引用。 @public */
export interface ThemeDefaultShapeDefinition {
    readonly spPr: DrawingShapeProperties;
    readonly bodyPr: DrawingTextBodyPr;
    readonly lstStyle: DrawingTextListStyle;
    readonly style: DrawingShapeStyle | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 主题的形状、线条和文本默认声明（a:objectDefaults）。 @public */
export interface ThemeObjectDefaults {
    readonly spDef: ThemeDefaultShapeDefinition | undefined;
    readonly lnDef: ThemeDefaultShapeDefinition | undefined;
    readonly txDef: ThemeDefaultShapeDefinition | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

export function readThemeObjectDefaults(
    r: XmlReader,
    ns: string,
    ctx: PartParseContext,
): ThemeObjectDefaults {
    const code = 'INVALID_THEME';
    const path = ctx.path;
    function fail(message: string): never {
        throw new DrawingMlError(code, `${message} in <a:objectDefaults> in ${path}`, { path });
    }
    function sequence(
        order: readonly string[],
        required: number,
        read: (tag: XmlStartTag) => void,
    ) {
        let next = 0;
        r.readChildren((tag) => {
            if (tag.namespace !== ns) return;
            const index = order.indexOf(tag.name);
            if (index < next) fail(`Unexpected or misplaced <a:${tag.name}>`);
            if (next < required && index !== next) fail(`Missing <a:${order[next]}>`);
            next = index + 1;
            read(tag);
        });
    }
    function definition(): ThemeDefaultShapeDefinition {
        let spPr: DrawingShapeProperties | undefined;
        let bodyPr: DrawingTextBodyPr | undefined;
        let lstStyle: DrawingTextListStyle | undefined;
        let style: DrawingShapeStyle | undefined;
        let extLst: readonly DrawingExtension[] | undefined;
        sequence(['spPr', 'bodyPr', 'lstStyle', 'style', 'extLst'], 3, (tag) => {
            switch (tag.name) {
                case 'spPr':
                    spPr = readDrawingShapeProperties(r, tag, ns, code, ctx);
                    break;
                case 'bodyPr':
                    bodyPr = readBodyPr(r, tag, ns, code, path);
                    break;
                case 'lstStyle':
                    lstStyle = readDrawingTextListStyle(r, tag, ns, code, path);
                    break;
                case 'style':
                    style = readDrawingShapeStyle(r, ns, code, path);
                    break;
                case 'extLst':
                    extLst = readDrawingExtLst(r, ns, true, code, path);
                    break;
            }
        });
        return {
            spPr: spPr ?? fail('Missing <a:spPr>'),
            bodyPr: bodyPr ?? fail('Missing <a:bodyPr>'),
            lstStyle: lstStyle ?? fail('Missing <a:lstStyle>'),
            style,
            extLst,
        };
    }
    let spDef: ThemeDefaultShapeDefinition | undefined;
    let lnDef: ThemeDefaultShapeDefinition | undefined;
    let txDef: ThemeDefaultShapeDefinition | undefined;
    let extLst: readonly DrawingExtension[] | undefined;
    sequence(['spDef', 'lnDef', 'txDef', 'extLst'], 0, (tag) => {
        switch (tag.name) {
            case 'spDef':
                spDef = definition();
                break;
            case 'lnDef':
                lnDef = definition();
                break;
            case 'txDef':
                txDef = definition();
                break;
            case 'extLst':
                extLst = readDrawingExtLst(r, ns, true, code, path);
                break;
        }
    });
    return { spDef, lnDef, txDef, extLst };
}
