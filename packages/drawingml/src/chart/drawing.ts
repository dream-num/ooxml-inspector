import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { PartParseContext } from '../common/diagnostics.js';
import { MC_NS, readDrawingAlternatives } from '../common/drawing-alternatives.js';
import {
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    type DrawingMlPartModel,
    createDrawingMlPartBase,
    isDrawingMlChartNs,
} from '../common/namespace.js';
import { parseXmlBoolean } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import { type DrawingSize2D, readDrawingSize2D } from '../main/geometry.js';
import {
    type DrawingNonVisualShapeProps,
    readDrawingNonVisualShapeProps,
} from '../main/non-visual-locks.js';
import { type DrawingNonVisualProps, readNonVisualDrawingProps } from '../main/non-visual.js';
import { type DrawingShapeProperties, readDrawingShapeProperties } from '../main/shape-props.js';
import { type DrawingShapeStyle, readDrawingShapeStyle } from '../main/shape-style.js';
import { type DrawingTextBody, readDrawingTextBody } from '../main/text-body.js';
import { parseChartDoubleValue } from './values.js';

/** 图表内的相对坐标，两个分量均在 [0, 1]。 @public */
export interface ChartDrawingMarker {
    readonly x: number;
    readonly y: number;
}

/** 图表绘图形状，宏名和文字链接仅保留声明。 @public */
export interface ChartDrawingShape {
    readonly type: 'sp';
    readonly macro: string | undefined;
    readonly textlink: string | undefined;
    readonly fLocksText: boolean | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvSpPr: DrawingNonVisualShapeProps;
    readonly spPr: DrawingShapeProperties;
    readonly style: DrawingShapeStyle | undefined;
    readonly txBody: DrawingTextBody | undefined;
}

/** 除普通形状外仅标记对象种类，原文见 Part.xmlDocument()。 @public */
export type ChartDrawingObject =
    | ChartDrawingAlternatives<{ readonly objects: readonly ChartDrawingObject[] }>
    | ChartDrawingShape
    | { readonly type: 'pic' | 'grpSp' | 'cxnSp' | 'graphicFrame' };

/** 两种锚点起点均为相对坐标，绝对尺寸使用 EMU。 @public */
export type ChartDrawingAnchor =
    | {
          readonly type: 'relSizeAnchor';
          readonly from: ChartDrawingMarker;
          readonly to: ChartDrawingMarker;
          readonly object: ChartDrawingObject;
      }
    | {
          readonly type: 'absSizeAnchor';
          readonly from: ChartDrawingMarker;
          readonly ext: DrawingSize2D;
          readonly object: ChartDrawingObject;
      };

/** 保留所有兼容分支及其 Requires 绑定，不选择生效内容。 @public */
export interface ChartDrawingAlternatives<T> {
    readonly type: 'alternateContent';
    readonly choices: readonly (T & {
        readonly requires: string;
        readonly requiresNamespaces: readonly string[];
    })[];
    readonly fallback: T | undefined;
}
/** 顶层锚点或兼容分支。 @public */
export type ChartDrawingAnchorEntry =
    | ChartDrawingAnchor
    | ChartDrawingAlternatives<{ readonly anchors: readonly ChartDrawingAnchorEntry[] }>;
/** 图表独立绘图部件（ECMA-376 Part 1 §14.2.2、§21.3）。 @public */
export interface ChartDrawingPart extends DrawingMlPartModel {
    readonly anchors: readonly ChartDrawingAnchorEntry[];
}

const code = 'INVALID_CHART';
class ChartDrawingContext extends PartParseContext {
    readonly main: string;
    readonly ns: string;
    constructor(
        readonly r: XmlReader,
        path: string,
    ) {
        super(path);
        const root = r.readRoot();
        if (root.name !== 'userShapes' || !isDrawingMlChartNs(root.namespace))
            this.fail('Expected <c:userShapes>');
        const strict = root.namespace === DRAWINGML_CHART_STRICT_NS;
        this.main = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        this.ns = strict
            ? 'http://purl.oclc.org/ooxml/drawingml/chartDrawing'
            : 'http://schemas.openxmlformats.org/drawingml/2006/chartDrawing';
    }
    fail(message: string): never {
        throw new DrawingMlError(code, `${message} in ${this.path}`, { path: this.path });
    }
    required<T>(value: T | undefined, key: string): T {
        return value ?? this.fail(`Missing <cdr:${key}>`);
    }
    sequence(keys: readonly string[], read: (tag: XmlStartTag) => void) {
        let last = -1;
        this.r.readChildren((tag) => {
            if (tag.namespace !== this.ns) return;
            const index = keys.indexOf(tag.name);
            if (index <= last) this.fail(`Unexpected <cdr:${tag.name}>`);
            last = index;
            read(tag);
        });
    }
}

function readShape(ctx: ChartDrawingContext, tag: XmlStartTag): ChartDrawingShape {
    const { r, main, path } = ctx;
    const flag = (key: string) => {
        const raw = tag.attr(key);
        return raw === undefined ? undefined : parseXmlBoolean(raw, `<cdr:sp> ${key}`, code, path);
    };
    const macro = tag.attr('macro');
    const textlink = tag.attr('textlink');
    const fLocksText = flag('fLocksText');
    const fPublished = flag('fPublished');
    let cNvPr: DrawingNonVisualProps | undefined;
    let cNvSpPr: DrawingNonVisualShapeProps | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let style: DrawingShapeStyle | undefined;
    let txBody: DrawingTextBody | undefined;
    ctx.sequence(['nvSpPr', 'spPr', 'style', 'txBody'], (child) => {
        switch (child.name) {
            case 'nvSpPr':
                ctx.sequence(['cNvPr', 'cNvSpPr'], (item) => {
                    if (item.name === 'cNvPr')
                        cNvPr = readNonVisualDrawingProps(r, item, main, code, path);
                    else cNvSpPr = readDrawingNonVisualShapeProps(r, item, main, code, path);
                });
                break;
            case 'spPr':
                spPr = readDrawingShapeProperties(r, child, main, code, ctx);
                break;
            case 'style':
                style = readDrawingShapeStyle(r, main, code, path);
                break;
            case 'txBody':
                txBody = readDrawingTextBody(r, main, code, path);
                break;
        }
    });
    return {
        type: 'sp',
        macro,
        textlink,
        fLocksText,
        fPublished,
        cNvPr: ctx.required(cNvPr, 'cNvPr'),
        cNvSpPr: ctx.required(cNvSpPr, 'cNvSpPr'),
        spPr: ctx.required(spPr, 'spPr'),
        style,
        txBody,
    };
}

function readMarker(ctx: ChartDrawingContext): ChartDrawingMarker {
    let x: number | undefined;
    let y: number | undefined;
    ctx.sequence(['x', 'y'], (child) => {
        const value = parseChartDoubleValue(ctx.r.readText(), `<cdr:${child.name}>`, ctx.path, {
            minInclusive: 0,
            maxInclusive: 1,
        });
        if (child.name === 'x') x = value;
        else y = value;
    });
    return { x: ctx.required(x, 'x'), y: ctx.required(y, 'y') };
}

const MAX_DEPTH = 32;
function alternate(tag: XmlStartTag) {
    return tag.namespace === MC_NS && tag.name === 'AlternateContent';
}
function readObject(
    ctx: ChartDrawingContext,
    tag: XmlStartTag,
    depth: number,
): ChartDrawingObject | undefined {
    if (alternate(tag)) {
        if (depth >= MAX_DEPTH) ctx.fail('Too many nested chart drawing alternatives');
        return readDrawingAlternatives(ctx, tag, () => {
            const objects: ChartDrawingObject[] = [];
            ctx.r.readChildren((child) => {
                const object = readObject(ctx, child, depth + 1);
                if (!object) return;
                if (objects.length) ctx.fail('Multiple chart drawing objects in one branch');
                objects.push(object);
            });
            return { objects };
        });
    }
    if (tag.namespace === ctx.ns) {
        switch (tag.name) {
            case 'sp':
                return readShape(ctx, tag);
            case 'pic':
            case 'graphicFrame':
            case 'cxnSp':
            case 'grpSp':
                return { type: tag.name };
            default:
                ctx.fail(`Unexpected <cdr:${tag.name}>`);
        }
    }
    if (tag.namespace === MC_NS || tag.namespace === ctx.main) ctx.fail(`Unexpected <${tag.name}>`);
    return undefined;
}
function readAnchor(
    ctx: ChartDrawingContext,
    type: ChartDrawingAnchor['type'],
    depth: number,
): ChartDrawingAnchor {
    let from: ChartDrawingMarker | undefined;
    let to: ChartDrawingMarker | undefined;
    let ext: DrawingSize2D | undefined;
    let object: ChartDrawingObject | undefined;
    ctx.r.readChildren((child) => {
        if (child.namespace === ctx.ns) {
            if (!from && child.name === 'from') {
                from = readMarker(ctx);
                return;
            }
            if (from && !to && type === 'relSizeAnchor' && child.name === 'to') {
                to = readMarker(ctx);
                return;
            }
            if (from && !ext && type === 'absSizeAnchor' && child.name === 'ext') {
                ext = readDrawingSize2D(child, '<cdr:ext>', code, ctx.path);
                return;
            }
        }
        const value = readObject(ctx, child, depth);
        if (!value) return;
        if (object || (!to && !ext)) ctx.fail('Unexpected chart drawing object');
        object = value;
    });
    if (!object || !from) return ctx.fail('Expected chart drawing origin and object');
    return type === 'relSizeAnchor'
        ? { type, from, to: ctx.required(to, 'to'), object }
        : { type, from, ext: ctx.required(ext, 'ext'), object };
}

function readAnchors(ctx: ChartDrawingContext, depth: number): ChartDrawingAnchorEntry[] {
    const anchors: ChartDrawingAnchorEntry[] = [];
    ctx.r.readChildren((child) => {
        if (alternate(child)) {
            if (depth >= MAX_DEPTH) ctx.fail('Too many nested chart drawing alternatives');
            anchors.push(
                readDrawingAlternatives(ctx, child, () => ({
                    anchors: readAnchors(ctx, depth + 1),
                })),
            );
        } else if (child.namespace === ctx.ns) {
            if (child.name === 'relSizeAnchor' || child.name === 'absSizeAnchor')
                anchors.push(readAnchor(ctx, child.name, depth));
            else ctx.fail(`Unexpected <cdr:${child.name}>`);
        } else if (child.namespace === MC_NS || child.namespace === ctx.main)
            ctx.fail(`Unexpected <${child.name}>`);
    });
    return anchors;
}

/** 读取图表关联的绘图，不解析嵌套关系或合并宿主形状。 @public */
export function parseChartDrawingPart(part: Part): ChartDrawingPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const ctx = new ChartDrawingContext(r, part.path);
        const anchors = readAnchors(ctx, 0);
        return { ...createDrawingMlPartBase(part, bytes, ctx.diagnostics()), anchors };
    });
}
