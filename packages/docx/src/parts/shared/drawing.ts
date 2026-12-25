import {
    DRAWINGML_CHART_EX_NS,
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    type DrawingBlipFill,
    type DrawingCoordinate,
    type DrawingExtension,
    type DrawingGroupShapeProperties,
    DrawingMlError,
    type DrawingNonVisualConnectorProps,
    type DrawingNonVisualGraphicFrameProps,
    type DrawingNonVisualGroupShapeProps,
    type DrawingNonVisualPictureProps,
    type DrawingNonVisualProps,
    type DrawingNonVisualShapeProps,
    type DrawingPoint2D,
    type DrawingShapeProperties,
    type DrawingShapeStyle,
    type DrawingSize2D,
    type DrawingTextBodyPr,
    type DrawingTransform2D,
    parseDrawingCoordinate,
    readDrawingBlipFill,
    readDrawingExtLst,
    readDrawingGroupShapeProperties,
    readDrawingNonVisualConnectorProps,
    readDrawingNonVisualGraphicFrameProps,
    readDrawingNonVisualGroupShapeProps,
    readDrawingNonVisualPictureProps,
    readDrawingNonVisualShapeProps,
    readDrawingPoint2D,
    readDrawingShapeProperties,
    readDrawingShapeStyle,
    readDrawingSize2D,
    readDrawingTextBodyPr,
    readDrawingTransform2D,
    readNonVisualDrawingProps,
} from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    OFFICE_REL_NS,
    PIC_NS,
    PIC_STRICT_NS,
    WNE_NS,
    WPG_NS,
    WPS_NS,
    WP_NS,
    WP_STRICT_NS,
} from '../../common/namespace.js';
import { parseDecimalNumber, parseOnOff } from '../../common/xml-attr.js';
import { DocxError } from '../../errors.js';
import { type BodyBlock, readBlockContainer } from './block.js';
import { type WordHost, invalid, isAlternateContent } from './reader.js';

const MAX_MCE_DEPTH = 32;
const MAX_DRAWING_DEPTH = 32;
const MAX_GROUP_DEPTH = 32;

export interface AlternateContent<T> {
    readonly choices: readonly (T & {
        /** 保留 Requires 原文，命名空间列表按前缀顺序解析。 */
        readonly requires: string;
        readonly requiresNamespaces: readonly string[];
    })[];
    readonly fallback: T | undefined;
}

/** @public */
export interface WordPicture {
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvPicPr: DrawingNonVisualPictureProps;
    readonly blipFill: DrawingBlipFill;
    readonly spPr: DrawingShapeProperties;
}

/** 首框保存整条文本流，省略 id 时不补零。 @public */
export interface WordTextbox {
    readonly id: number | undefined;
    /** 各内容容器按声明顺序占用的块数，区分省略与显式空容器。 */
    readonly txbxContent: readonly { readonly namespace: string; readonly blockCount: number }[];
    readonly blocks: readonly BodyBlock[];
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 后续框仅记录文本流标识和序号，不解析首框。 @public */
export interface WordLinkedTextbox {
    readonly id: number;
    readonly seq: number;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 普通形状与连接符的非视觉属性二选一，首框与后续框互斥。 @public */
export interface WordprocessingShape {
    readonly normalEastAsianFlow: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps | undefined;
    readonly cNvSpPr: DrawingNonVisualShapeProps | undefined;
    readonly cNvCnPr: DrawingNonVisualConnectorProps | undefined;
    readonly spPr: DrawingShapeProperties;
    readonly style: DrawingShapeStyle | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
    readonly txbx: WordTextbox | undefined;
    readonly linkedTxbx: WordLinkedTextbox | undefined;
    readonly bodyPr: DrawingTextBodyPr;
}

/** 组合成员中的图形框，保留自身变换与图形载荷。 @public */
export interface WordGraphicFrame {
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvFrPr: DrawingNonVisualGraphicFrameProps;
    readonly xfrm: DrawingTransform2D;
    readonly graphic: WordGraphic;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 组合的直属成员，不展开内层组合。 @public */
export type WordGroupItem =
    | { readonly type: 'shape'; readonly shape: WordprocessingShape }
    | { readonly type: 'group'; readonly group: WordprocessingGroup }
    | { readonly type: 'picture'; readonly picture: WordPicture }
    | { readonly type: 'graphicFrame'; readonly graphicFrame: WordGraphicFrame };

/** wpg:wgp 与内层 wpg:grpSp 共用的组合声明。 @public */
export interface WordprocessingGroup {
    readonly cNvPr: DrawingNonVisualProps | undefined;
    readonly cNvGrpSpPr: DrawingNonVisualGroupShapeProps;
    readonly grpSpPr: DrawingGroupShapeProperties;
    readonly items: readonly WordGroupItem[];
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/**
 * a:graphicData 的直接载荷，每种已建模载荷至多一项，关系标识相对当前宿主 Part。
 * @public
 */
export interface WordGraphic {
    readonly uri: string;
    readonly shape?: WordprocessingShape;
    readonly group?: WordprocessingGroup;
    readonly picture: WordPicture | undefined;
    readonly chartRId: string | undefined;
    readonly chartExRId: string | undefined;
}

interface Distances {
    readonly distT: number | undefined;
    readonly distB: number | undefined;
    readonly distL: number | undefined;
    readonly distR: number | undefined;
}

interface EffectExtent {
    readonly l: DrawingCoordinate;
    readonly t: DrawingCoordinate;
    readonly r: DrawingCoordinate;
    readonly b: DrawingCoordinate;
}

const WRAP_TEXT = ['bothSides', 'left', 'right', 'largest'] as const;
type WrapText = (typeof WRAP_TEXT)[number];

/**
 * wp:anchor 的文字环绕声明，保留环绕元素自身的间距（EMU）。
 * @public
 */
export type WordWrap =
    | { readonly type: 'wrapNone' }
    | (Distances & {
          readonly type: 'wrapSquare';
          readonly wrapText: WrapText;
          readonly effectExtent: EffectExtent | undefined;
      })
    | (Pick<Distances, 'distT' | 'distB'> & {
          readonly type: 'wrapTopAndBottom';
          readonly effectExtent: EffectExtent | undefined;
      })
    | (Pick<Distances, 'distL' | 'distR'> & {
          readonly type: 'wrapTight' | 'wrapThrough';
          readonly wrapText: WrapText;
          readonly wrapPolygon: {
              readonly edited: boolean | undefined;
              readonly start: DrawingPoint2D;
              readonly lineTo: readonly DrawingPoint2D[];
          };
      });

const H_FROM = [
    'margin',
    'page',
    'column',
    'character',
    'leftMargin',
    'rightMargin',
    'insideMargin',
    'outsideMargin',
] as const;
const V_FROM = [
    'margin',
    'page',
    'paragraph',
    'line',
    'topMargin',
    'bottomMargin',
    'insideMargin',
    'outsideMargin',
] as const;
const H_ALIGN = ['left', 'right', 'center', 'inside', 'outside'] as const;
const V_ALIGN = ['top', 'bottom', 'center', 'inside', 'outside'] as const;

type Position<F extends string, A extends string> = { readonly relativeFrom: F } & (
    | { readonly align: A; readonly posOffset: undefined }
    | { readonly align: undefined; readonly posOffset: number }
    | { readonly align: undefined; readonly posOffset: undefined }
);

interface DrawingFrame extends Distances {
    readonly extent: DrawingSize2D;
    readonly effectExtent: EffectExtent | undefined;
    readonly docPr: DrawingNonVisualProps;
    readonly cNvGraphicFramePr: DrawingNonVisualGraphicFrameProps | undefined;
    readonly graphic: WordGraphic;
}

/** @public */
export interface WordInline extends DrawingFrame {
    readonly type: 'inline';
}

/**
 * 浮动对象。定位偏移与间距的单位为 EMU，不计算最终位置。
 * @public
 */
export interface WordAnchor extends DrawingFrame {
    readonly type: 'anchor';
    /** simplePos 属性，省略时不补值。 */
    readonly simplePos: boolean | undefined;
    readonly relativeHeight: number;
    readonly behindDoc: boolean;
    readonly locked: boolean;
    readonly layoutInCell: boolean;
    readonly hidden: boolean | undefined;
    readonly allowOverlap: boolean;
    /** wp:simplePos 子元素，无论是否启用简单定位都必需。 */
    readonly simplePosPoint: DrawingPoint2D;
    readonly positionH: Position<(typeof H_FROM)[number], (typeof H_ALIGN)[number]>;
    readonly positionV: Position<(typeof V_FROM)[number], (typeof V_ALIGN)[number]>;
    readonly wrap: WordWrap;
}

/** @public */
export type WordDrawingItem =
    | WordInline
    | WordAnchor
    | ({ readonly type: 'alternateContent' } & AlternateContent<WordDrawing>);

/**
 * w:drawing 的直属对象或兼容分支内的对象序列，允许空序列。
 * @public
 */
export interface WordDrawing {
    readonly items: readonly WordDrawingItem[];
}

function token(raw: string): string {
    return raw.replace(/[ \t\r\n]+/g, ' ').replace(/^ | $/g, '');
}

/** 两个对象位共用同一条嵌套路径，分支读取期间仍可解析 Choice 局部绑定。 */
export function readAlternateContent<T extends object>(
    r: XmlReader,
    host: WordHost,
    tag: XmlStartTag,
    depth: number,
    read: (depth: number) => T,
): AlternateContent<T> {
    if (depth >= MAX_MCE_DEPTH) invalid(host, 'AlternateContent nesting exceeds 32 levels');
    const mc = tag.namespace;
    function checkAttributes(element: XmlStartTag) {
        for (const attr of element.attrs()) {
            if (
                (!attr.namespace && !(element.name === 'Choice' && attr.name === 'Requires')) ||
                (attr.namespace === mc && attr.name === 'Requires') ||
                (attr.namespace === 'http://www.w3.org/XML/1998/namespace' &&
                    (attr.name === 'lang' || attr.name === 'space'))
            )
                invalid(host, `Invalid attribute ${attr.name} on <mc:${element.name}>`);
        }
    }
    checkAttributes(tag);
    const choices: AlternateContent<T>['choices'][number][] = [];
    let fallback: T | undefined;
    r.readChildren((branch) => {
        if (branch.namespace !== mc || fallback !== undefined)
            invalid(host, `Unexpected <${branch.name}> in <mc:AlternateContent>`);
        checkAttributes(branch);
        if (branch.name === 'Choice') {
            const requires = branch.attr('Requires') ?? '';
            const prefixes = token(requires);
            if (!prefixes) invalid(host, 'Missing Requires on <mc:Choice>');
            const requiresNamespaces = prefixes.split(' ').map((prefix) => {
                if (prefix === 'xmlns' || prefix.includes(':'))
                    invalid(host, `Invalid prefix ${prefix} in Requires`);
                return (
                    branch.resolveNamespace(prefix) ??
                    invalid(host, `Unbound prefix ${prefix} in Requires`)
                );
            });
            choices.push({ requires, requiresNamespaces, ...read(depth + 1) });
        } else if (branch.name === 'Fallback' && choices.length) fallback = read(depth + 1);
        else invalid(host, `Unexpected <mc:${branch.name}> in <mc:AlternateContent>`);
    });
    if (!choices.length) invalid(host, 'Missing <mc:Choice> in <mc:AlternateContent>');
    return { choices, fallback };
}

function integer(host: WordHost, raw: string, name: string, signed = false) {
    const value = parseDecimalNumber(raw);
    if (
        typeof value !== 'number' ||
        (signed ? value < -2147483648 || value > 2147483647 : value < 0 || value > 4294967295)
    )
        invalid(host, `Invalid integer ${name}=${JSON.stringify(raw)}`);
    return value;
}

function enumeration<T extends string>(
    host: WordHost,
    raw: string | undefined,
    name: string,
    values: readonly T[],
): T {
    const value = raw === undefined ? undefined : token(raw);
    return values.find((v) => v === value) ?? invalid(host, `Invalid or missing ${name}`);
}

function bool(host: WordHost, tag: XmlStartTag, name: string) {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    return parseOnOff(raw, true) ?? invalid(host, `Invalid boolean ${tag.name}/@${name}`);
}

function unsignedAttr(host: WordHost, tag: XmlStartTag, name: string) {
    const raw = tag.attr(name);
    return raw === undefined ? undefined : integer(host, raw, name);
}

function horizontal(host: WordHost, tag: XmlStartTag) {
    return { distL: unsignedAttr(host, tag, 'distL'), distR: unsignedAttr(host, tag, 'distR') };
}

function vertical(host: WordHost, tag: XmlStartTag) {
    return { distT: unsignedAttr(host, tag, 'distT'), distB: unsignedAttr(host, tag, 'distB') };
}

function anchorAttributes(host: WordHost, tag: XmlStartTag) {
    const requiredBool = (name: string) =>
        bool(host, tag, name) ?? invalid(host, `Missing anchor/@${name}`);
    return {
        simplePos: bool(host, tag, 'simplePos'),
        relativeHeight:
            unsignedAttr(host, tag, 'relativeHeight') ??
            invalid(host, 'Missing anchor/@relativeHeight'),
        behindDoc: requiredBool('behindDoc'),
        locked: requiredBool('locked'),
        layoutInCell: requiredBool('layoutInCell'),
        hidden: bool(host, tag, 'hidden'),
        allowOverlap: requiredBool('allowOverlap'),
    };
}

class DrawingReader {
    private readonly wp: string;
    private readonly a: string;
    private readonly pic: string;
    private readonly chart: string;
    constructor(
        private readonly r: XmlReader,
        private readonly host: WordHost,
    ) {
        this.wp = host.isStrict ? WP_STRICT_NS : WP_NS;
        this.a = host.isStrict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        this.pic = host.isStrict ? PIC_STRICT_NS : PIC_NS;
        this.chart = host.isStrict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS;
    }

    private required<T>(value: T | undefined, name: string): T {
        return value ?? invalid(this.host, `Missing required ${name}`);
    }

    /** 只跳过扩展命名空间。宿主和绘图的已知命名空间须符合当前位置。 */
    private children(ns: string | readonly string[], visit: (tag: XmlStartTag) => void) {
        this.r.readChildren((child) => {
            if (
                typeof ns === 'string'
                    ? child.namespace === ns
                    : child.namespace && ns.includes(child.namespace)
            )
                visit(child);
            else if (
                child.namespace === WPS_NS ||
                child.namespace === WPG_NS ||
                child.namespace === WNE_NS ||
                child.namespace === this.wp ||
                child.namespace === this.a ||
                child.namespace === this.pic ||
                child.namespace === this.host.ns
            )
                invalid(this.host, `Unexpected <${child.name}> in drawing`);
        });
    }

    private empty(ns: string) {
        this.children(ns, (child) =>
            invalid(this.host, `Unexpected <${child.name}> in empty drawing element`),
        );
    }

    private point(tag: XmlStartTag) {
        const value = readDrawingPoint2D(tag, tag.name, 'INVALID_DRAWING', this.host.partPath);
        this.empty(this.wp);
        return value;
    }

    private effectExtent(tag: XmlStartTag): EffectExtent {
        const side = (name: string) =>
            parseDrawingCoordinate(
                this.required(tag.attr(name), `effectExtent/@${name}`),
                name,
                'INVALID_DRAWING',
                this.host.partPath,
            );
        const value = { l: side('l'), t: side('t'), r: side('r'), b: side('b') };
        this.empty(this.wp);
        return value;
    }

    private position<F extends string, A extends string>(
        tag: XmlStartTag,
        from: readonly F[],
        align: readonly A[],
    ): Position<F, A> {
        const parent = tag.name;
        const relativeFrom = enumeration(
            this.host,
            tag.attr('relativeFrom'),
            `${tag.name}/@relativeFrom`,
            from,
        );
        let value: Position<F, A> | undefined;
        let hasAlternateContent = false;
        this.r.readChildren((child) => {
            if (child.namespace !== this.wp) {
                if (isAlternateContent(child)) hasAlternateContent = true;
                return;
            }
            if (value || (child.name !== 'align' && child.name !== 'posOffset'))
                invalid(this.host, `Unexpected <wp:${child.name}> in ${parent}`);
            const name = child.name;
            const raw = this.r.readSimpleText();
            if (raw === undefined) invalid(this.host, `Unexpected child in <wp:${name}>`);
            value =
                name === 'align'
                    ? {
                          relativeFrom,
                          align: enumeration(this.host, raw, 'align', align),
                          posOffset: undefined,
                      }
                    : {
                          relativeFrom,
                          align: undefined,
                          posOffset: integer(this.host, raw, 'posOffset', true),
                      };
        });
        if (!value && hasAlternateContent) {
            return { relativeFrom, align: undefined, posOffset: undefined };
        }
        return this.required(value, 'wp:align or wp:posOffset');
    }

    private polygon(tag: XmlStartTag) {
        const edited = bool(this.host, tag, 'edited');
        let start: DrawingPoint2D | undefined;
        const lineTo: DrawingPoint2D[] = [];
        this.children(this.wp, (child) => {
            if (!start && child.name === 'start') start = this.point(child);
            else if (start && child.name === 'lineTo') lineTo.push(this.point(child));
            else invalid(this.host, `Unexpected <wp:${child.name}> in wrapPolygon`);
        });
        if (lineTo.length < 2)
            invalid(this.host, 'Expected at least two <wp:lineTo> in wrapPolygon');
        return { edited, start: this.required(start, 'wp:start'), lineTo };
    }

    private wrap(tag: XmlStartTag): WordWrap {
        const { host, wp } = this;
        const type = tag.name;
        if (type === 'wrapNone') {
            this.empty(wp);
            return { type };
        }
        const wrapText = () => enumeration(host, tag.attr('wrapText'), 'wrapText', WRAP_TEXT);
        if (type === 'wrapTight' || type === 'wrapThrough') {
            const attrs = { wrapText: wrapText(), ...horizontal(host, tag) };
            let polygon: ReturnType<DrawingReader['polygon']> | undefined;
            this.children(wp, (child) => {
                if (polygon || child.name !== 'wrapPolygon')
                    invalid(host, `Unexpected <wp:${child.name}> in ${type}`);
                polygon = this.polygon(child);
            });
            return { type, ...attrs, wrapPolygon: this.required(polygon, 'wp:wrapPolygon') };
        }
        if (type !== 'wrapSquare' && type !== 'wrapTopAndBottom')
            invalid(host, `Unexpected <wp:${type}>`);
        const attrs = vertical(host, tag);
        const square =
            type === 'wrapSquare' ? { ...horizontal(host, tag), wrapText: wrapText() } : undefined;
        let effectExtent: EffectExtent | undefined;
        this.children(wp, (child) => {
            if (effectExtent || child.name !== 'effectExtent')
                invalid(host, `Unexpected <wp:${child.name}> in ${type}`);
            effectExtent = this.effectExtent(child);
        });
        return square
            ? { type: 'wrapSquare', ...attrs, ...square, effectExtent }
            : { type: 'wrapTopAndBottom', ...attrs, effectExtent };
    }

    private picture(): WordPicture {
        const {
            r,
            a,
            host: { partPath, ctx },
        } = this;
        let cNvPr: DrawingNonVisualProps | undefined;
        let cNvPicPr: DrawingNonVisualPictureProps | undefined;
        let blipFill: DrawingBlipFill | undefined;
        let spPr: DrawingShapeProperties | undefined;
        this.children(this.pic, (child) => {
            if (child.name === 'nvPicPr' && !cNvPr) {
                this.children(this.pic, (prop) => {
                    if (prop.name === 'cNvPr' && !cNvPr)
                        cNvPr = readNonVisualDrawingProps(r, prop, a, 'INVALID_DRAWING', partPath);
                    else if (prop.name === 'cNvPicPr' && cNvPr && !cNvPicPr)
                        cNvPicPr = readDrawingNonVisualPictureProps(
                            r,
                            prop,
                            a,
                            'INVALID_DRAWING',
                            partPath,
                        );
                    else invalid(this.host, `Unexpected <pic:${prop.name}> in nvPicPr`);
                });
                this.required(cNvPicPr, 'pic:cNvPicPr');
            } else if (child.name === 'blipFill' && cNvPicPr && !blipFill)
                blipFill = readDrawingBlipFill(r, child, a, 'INVALID_DRAWING', partPath);
            else if (child.name === 'spPr' && blipFill && !spPr)
                spPr = readDrawingShapeProperties(r, child, a, 'INVALID_DRAWING', ctx);
            else invalid(this.host, `Unexpected <pic:${child.name}> in pic:pic`);
        });
        return {
            cNvPr: this.required(cNvPr, 'pic:cNvPr'),
            cNvPicPr: this.required(cNvPicPr, 'pic:cNvPicPr'),
            blipFill: this.required(blipFill, 'pic:blipFill'),
            spPr: this.required(spPr, 'pic:spPr'),
        };
    }

    // MS-ODRAWXML §5.2、§5.4 导入 2006 DrawingML，Strict 宿主还可沿用自身的 Main。
    private mainNamespaces(ns: string) {
        return this.host.isStrict && (ns === WPS_NS || ns === WPG_NS)
            ? [this.a, DRAWINGML_MAIN_NS]
            : [this.a];
    }

    private extensions(ns: string) {
        return readDrawingExtLst(
            this.r,
            this.mainNamespaces(ns),
            true,
            'INVALID_DRAWING',
            this.host.partPath,
            undefined,
            ns,
        );
    }

    private textboxId(tag: XmlStartTag, name: 'id' | 'seq') {
        const value = unsignedAttr(this.host, tag, name);
        if (value !== undefined && value > 65535)
            invalid(this.host, `Out-of-range ${tag.name}/@${name}`);
        return value;
    }

    private linkedTextbox(tag: XmlStartTag, ns: string): WordLinkedTextbox {
        const id = this.required(this.textboxId(tag, 'id'), 'linkedTxbx/@id');
        const seq = this.required(this.textboxId(tag, 'seq'), 'linkedTxbx/@seq');
        let extLst: WordLinkedTextbox['extLst'];
        this.children(ns, (child) => {
            if (child.name !== 'extLst' || extLst)
                invalid(this.host, `Unexpected <${child.name}> in linkedTxbx`);
            extLst = this.extensions(ns);
        });
        return { id, seq, extLst };
    }

    private textbox(tag: XmlStartTag, ns: string, groupDepth: number): WordTextbox {
        const { r, host } = this;
        const id = this.textboxId(tag, 'id');
        let extLst: WordTextbox['extLst'];
        const txbxContent: WordTextbox['txbxContent'][number][] = [];
        const blocks: BodyBlock[] = [];
        // 微软扩展可依次声明 w 和 wne。Word 重存的 Strict wp:txbx 也使用 wne。
        const primary = ns === WPS_NS ? host.ns : this.wp;
        this.children([ns, primary, WNE_NS], (child) => {
            const namespace = child.namespace;
            if (!extLst && namespace === ns && child.name === 'extLst') {
                extLst = this.extensions(ns);
                return;
            }
            const first = txbxContent[0];
            const primaryContent = namespace === primary && !first;
            const wneContent =
                namespace === WNE_NS &&
                (ns === WPS_NS || host.isStrict) &&
                (!first ||
                    (ns === WPS_NS && txbxContent.length === 1 && first.namespace === primary));
            if (extLst || child.name !== 'txbxContent' || (!primaryContent && !wneContent))
                invalid(host, `Unexpected <${child.name}> in txbx`);
            if (host.isStrict && namespace === host.ns)
                host.ctx.warn('UNEXPECTED_ELEMENT', 'Strict w:txbxContent in wps:txbx', {
                    element: 'txbxContent',
                });
            const content = readBlockContainer(
                r,
                { ...host, groupDepth, inDeletion: false },
                'txbxContent',
            );
            txbxContent.push({ namespace, blockCount: content.blocks.length });
            for (const block of content.blocks) blocks.push(block);
        });
        if (ns === this.wp && !txbxContent.length) invalid(host, 'Missing wp:txbxContent');
        return { id, txbxContent, blocks, extLst };
    }

    private shape(tag: XmlStartTag, ns: string, groupDepth: number): WordprocessingShape {
        const { r, host } = this;
        const a = this.mainNamespaces(ns);
        const normalEastAsianFlow = bool(host, tag, 'normalEastAsianFlow');
        let cNvPr: DrawingNonVisualProps | undefined;
        let cNvSpPr: DrawingNonVisualShapeProps | undefined;
        let cNvCnPr: DrawingNonVisualConnectorProps | undefined;
        let spPr: DrawingShapeProperties | undefined;
        let style: DrawingShapeStyle | undefined;
        let extLst: WordprocessingShape['extLst'];
        let txbx: WordTextbox | undefined;
        let linkedTxbx: WordLinkedTextbox | undefined;
        let bodyPr: DrawingTextBodyPr | undefined;
        this.children(ns, (child) => {
            const name = child.name;
            if (!cNvSpPr && !cNvCnPr) {
                if (name === 'cNvPr' && !cNvPr)
                    cNvPr = readNonVisualDrawingProps(
                        r,
                        child,
                        a,
                        'INVALID_DRAWING',
                        host.partPath,
                    );
                else if (name === 'cNvSpPr')
                    cNvSpPr = readDrawingNonVisualShapeProps(
                        r,
                        child,
                        a,
                        'INVALID_DRAWING',
                        host.partPath,
                    );
                else if (name === 'cNvCnPr')
                    cNvCnPr = readDrawingNonVisualConnectorProps(
                        r,
                        child,
                        a,
                        'INVALID_DRAWING',
                        host.partPath,
                    );
                else invalid(host, 'Expected cNvSpPr or cNvCnPr in wsp');
            } else if (!spPr && name === 'spPr')
                spPr = readDrawingShapeProperties(r, child, a, 'INVALID_DRAWING', host.ctx);
            else if (spPr && !bodyPr && name === 'bodyPr')
                bodyPr = readDrawingTextBodyPr(r, child, a, 'INVALID_DRAWING', host.partPath);
            else if (!spPr || bodyPr || txbx || linkedTxbx)
                invalid(host, `Unexpected <${name}> in wsp`);
            else if (name === 'style' && !style && !extLst)
                style = readDrawingShapeStyle(r, a, 'INVALID_DRAWING', host.partPath);
            else if (name === 'extLst' && !extLst) extLst = this.extensions(ns);
            else if (name === 'txbx') txbx = this.textbox(child, ns, groupDepth);
            else if (name === 'linkedTxbx') linkedTxbx = this.linkedTextbox(child, ns);
            else invalid(host, `Unexpected <${name}> in wsp`);
        });
        if (!cNvSpPr && !cNvCnPr) invalid(host, 'Missing cNvSpPr or cNvCnPr in wsp');
        return {
            normalEastAsianFlow,
            cNvPr,
            cNvSpPr,
            cNvCnPr,
            spPr: this.required(spPr, 'spPr'),
            style,
            extLst,
            txbx,
            linkedTxbx,
            bodyPr: this.required(bodyPr, 'bodyPr'),
        };
    }

    private graphicFrame(ns: string, groupDepth: number): WordGraphicFrame {
        const { r, host } = this;
        const a = this.mainNamespaces(ns);
        let cNvPr: DrawingNonVisualProps | undefined;
        let cNvFrPr: DrawingNonVisualGraphicFrameProps | undefined;
        let xfrm: DrawingTransform2D | undefined;
        let graphic: WordGraphic | undefined;
        let extLst: WordGraphicFrame['extLst'];
        this.children([ns, ...a], (tag) => {
            if (tag.namespace && tag.namespace !== ns) {
                if (tag.name !== 'graphic' || !xfrm || graphic)
                    invalid(host, `Unexpected <a:${tag.name}> in graphicFrame`);
                graphic = this.graphic(groupDepth, tag.namespace);
            } else if (tag.name === 'cNvPr' && !cNvPr)
                cNvPr = readNonVisualDrawingProps(r, tag, a, 'INVALID_DRAWING', host.partPath);
            else if (tag.name === 'cNvFrPr' && cNvPr && !cNvFrPr)
                cNvFrPr = readDrawingNonVisualGraphicFrameProps(
                    r,
                    tag,
                    a,
                    'INVALID_DRAWING',
                    host.partPath,
                );
            else if (tag.name === 'xfrm' && cNvFrPr && !xfrm)
                xfrm = readDrawingTransform2D(r, tag, a, 'INVALID_DRAWING', host.partPath);
            else if (tag.name === 'extLst' && graphic && !extLst) extLst = this.extensions(ns);
            else invalid(host, `Unexpected <${tag.name}> in graphicFrame`);
        });
        return {
            cNvPr: this.required(cNvPr, 'cNvPr'),
            cNvFrPr: this.required(cNvFrPr, 'cNvFrPr'),
            xfrm: this.required(xfrm, 'xfrm'),
            graphic: this.required(graphic, 'a:graphic'),
            extLst,
        };
    }

    private group(ns: string, depth: number): WordprocessingGroup {
        const { r, host } = this;
        const a = this.mainNamespaces(ns);
        if (depth > MAX_GROUP_DEPTH) invalid(host, 'Group nesting exceeds 32 levels');
        const shapeNs = ns === WPG_NS ? WPS_NS : this.wp;
        let cNvPr: DrawingNonVisualProps | undefined;
        let cNvGrpSpPr: DrawingNonVisualGroupShapeProps | undefined;
        let grpSpPr: DrawingGroupShapeProperties | undefined;
        let extLst: WordprocessingGroup['extLst'];
        const items: WordGroupItem[] = [];
        this.children([ns, shapeNs, this.pic], (tag) => {
            const { namespace, name } = tag;
            if (namespace === ns && name === 'cNvPr' && !cNvPr && !cNvGrpSpPr)
                cNvPr = readNonVisualDrawingProps(r, tag, a, 'INVALID_DRAWING', host.partPath);
            else if (namespace === ns && name === 'cNvGrpSpPr' && !cNvGrpSpPr)
                cNvGrpSpPr = readDrawingNonVisualGroupShapeProps(
                    r,
                    tag,
                    a,
                    'INVALID_DRAWING',
                    host.partPath,
                );
            else if (namespace === ns && name === 'grpSpPr' && cNvGrpSpPr && !grpSpPr)
                grpSpPr = readDrawingGroupShapeProperties(
                    r,
                    tag,
                    a,
                    'INVALID_DRAWING',
                    host.partPath,
                );
            else if (!grpSpPr || extLst) invalid(host, `Unexpected <${name}> in group`);
            else if (namespace === shapeNs && name === 'wsp')
                items.push({ type: 'shape', shape: this.shape(tag, shapeNs, depth) });
            else if (namespace === this.pic && name === 'pic')
                items.push({ type: 'picture', picture: this.picture() });
            else if (namespace === ns && name === 'grpSp')
                items.push({ type: 'group', group: this.group(ns, depth + 1) });
            else if (namespace === ns && name === 'graphicFrame')
                items.push({ type: 'graphicFrame', graphicFrame: this.graphicFrame(ns, depth) });
            else if (namespace === ns && name === 'extLst') extLst = this.extensions(ns);
            else if (namespace !== this.wp || name !== 'contentPart')
                invalid(host, `Unexpected <${name}> in group`);
        });
        return {
            cNvPr,
            cNvGrpSpPr: this.required(cNvGrpSpPr, 'cNvGrpSpPr'),
            grpSpPr: this.required(grpSpPr, 'grpSpPr'),
            items,
            extLst,
        };
    }

    private graphic(groupDepth = this.host.groupDepth ?? 0, mainNs = this.a): WordGraphic {
        let graphic: WordGraphic | undefined;
        this.children(mainNs, (tag) => {
            if (graphic || tag.name !== 'graphicData')
                invalid(this.host, `Unexpected <a:${tag.name}> in a:graphic`);
            const uri = token(this.required(tag.attr('uri'), 'graphicData/@uri'));
            let shape: WordprocessingShape | undefined;
            let group: WordprocessingGroup | undefined;
            let picture: WordPicture | undefined;
            let chartRId: string | undefined;
            let chartExRId: string | undefined;
            this.r.readChildren((item) => {
                const { name, namespace } = item;
                if (name === 'wsp' && (namespace === WPS_NS || namespace === this.wp)) {
                    if (shape) invalid(this.host, 'Duplicate wsp in a:graphicData');
                    shape = this.shape(item, namespace, groupDepth);
                } else if (name === 'wgp' && (namespace === WPG_NS || namespace === this.wp)) {
                    if (group) invalid(this.host, 'Duplicate wgp in a:graphicData');
                    group = this.group(namespace, groupDepth + 1);
                } else if (name === 'pic' && namespace === this.pic) {
                    if (picture) invalid(this.host, 'Duplicate <pic:pic>');
                    picture = this.picture();
                } else if (
                    name === 'chart' &&
                    (namespace === this.chart || namespace === DRAWINGML_CHART_EX_NS)
                ) {
                    const extended = namespace === DRAWINGML_CHART_EX_NS;
                    const id = item.attr('id', extended ? OFFICE_REL_NS : this.host.relNs);
                    if (id === undefined || !token(id)) invalid(this.host, 'Missing chart/@r:id');
                    if (extended) {
                        if (chartExRId !== undefined) invalid(this.host, 'Duplicate <cx:chart>');
                        chartExRId = id;
                    } else {
                        if (chartRId !== undefined) invalid(this.host, 'Duplicate <c:chart>');
                        chartRId = id;
                    }
                    this.empty(namespace);
                }
            });
            graphic = {
                uri,
                ...(shape && { shape }),
                ...(group && { group }),
                picture,
                chartRId,
                chartExRId,
            };
        });
        return this.required(graphic, 'a:graphicData');
    }

    private frame(tag: XmlStartTag): WordInline | WordAnchor {
        const { r, a, host } = this;
        const parent = tag.name;
        const distances = { ...vertical(host, tag), ...horizontal(host, tag) };
        const anchor = tag.name === 'anchor' ? anchorAttributes(host, tag) : undefined;
        let simplePosPoint: DrawingPoint2D | undefined;
        let positionH: WordAnchor['positionH'] | undefined;
        let positionV: WordAnchor['positionV'] | undefined;
        let extent: DrawingSize2D | undefined;
        let effectExtent: EffectExtent | undefined;
        let wrap: WordWrap | undefined;
        let docPr: DrawingNonVisualProps | undefined;
        let cNvGraphicFramePr: DrawingNonVisualGraphicFrameProps | undefined;
        let graphic: WordGraphic | undefined;
        r.readChildren((child) => {
            const name = child.name;
            if (child.namespace === a && name === 'graphic' && docPr && !graphic) {
                graphic = this.graphic();
                return;
            }
            if (child.namespace !== this.wp) {
                if (
                    child.namespace === a ||
                    child.namespace === host.ns ||
                    child.namespace === this.pic
                )
                    invalid(host, `Unexpected <${name}> in wp:${parent}`);
                return;
            }
            if (anchor && name === 'simplePos' && !simplePosPoint)
                simplePosPoint = this.point(child);
            else if (simplePosPoint && name === 'positionH' && !positionH)
                positionH = this.position(child, H_FROM, H_ALIGN);
            else if (positionH && name === 'positionV' && !positionV)
                positionV = this.position(child, V_FROM, V_ALIGN);
            else if ((!anchor || positionV) && name === 'extent' && !extent) {
                extent = readDrawingSize2D(child, 'wp:extent', 'INVALID_DRAWING', host.partPath);
                this.empty(this.wp);
            } else if (extent && name === 'effectExtent' && !effectExtent && !wrap && !docPr)
                effectExtent = this.effectExtent(child);
            else if (anchor && extent && name.startsWith('wrap') && !wrap) wrap = this.wrap(child);
            else if (extent && (!anchor || wrap) && name === 'docPr' && !docPr)
                docPr = readNonVisualDrawingProps(r, child, a, 'INVALID_DRAWING', host.partPath);
            else if (docPr && name === 'cNvGraphicFramePr' && !cNvGraphicFramePr && !graphic)
                cNvGraphicFramePr = readDrawingNonVisualGraphicFrameProps(
                    r,
                    child,
                    a,
                    'INVALID_DRAWING',
                    host.partPath,
                );
            else
                invalid(host, `Unexpected, duplicate or out-of-order <wp:${name}> in wp:${parent}`);
        });
        const frame = {
            ...distances,
            extent: this.required(extent, 'wp:extent'),
            effectExtent,
            docPr: this.required(docPr, 'wp:docPr'),
            cNvGraphicFramePr,
            graphic: this.required(graphic, 'a:graphic'),
        };
        if (!anchor) return { type: 'inline', ...frame };
        return {
            type: 'anchor',
            ...anchor,
            simplePosPoint: this.required(simplePosPoint, 'wp:simplePos'),
            positionH: this.required(positionH, 'wp:positionH'),
            positionV: this.required(positionV, 'wp:positionV'),
            wrap: this.required(wrap, 'wrap'),
            ...frame,
        };
    }

    drawing(): WordDrawing {
        const depth = this.host.mceDepth ?? 0;
        const items: WordDrawingItem[] = [];
        this.r.readChildren((tag) => {
            if (isAlternateContent(tag)) {
                const branches = readAlternateContent(this.r, this.host, tag, depth, (next) =>
                    new DrawingReader(this.r, { ...this.host, mceDepth: next }).drawing(),
                );
                items.push({ type: 'alternateContent', ...branches });
            } else if (
                tag.namespace === this.wp &&
                (tag.name === 'inline' || tag.name === 'anchor')
            )
                items.push(this.frame(tag));
            else if (
                tag.namespace === this.wp ||
                tag.namespace === this.host.ns ||
                tag.namespace === this.a ||
                tag.namespace === this.pic
            )
                invalid(this.host, `Unexpected <${tag.name}> in w:drawing`);
        });
        return { items };
    }
}

export function readWordDrawing(r: XmlReader, host: WordHost, depth = 0): WordDrawing {
    try {
        const drawingDepth = (host.drawingDepth ?? 0) + 1;
        if (drawingDepth > MAX_DRAWING_DEPTH) invalid(host, 'Drawing nesting exceeds 32 levels');
        return new DrawingReader(r, { ...host, drawingDepth, mceDepth: depth }).drawing();
    } catch (error) {
        if (error instanceof DrawingMlError)
            throw new DocxError(host.errorCode, error.message, {
                path: host.partPath,
                cause: error,
            });
        throw error;
    }
}
