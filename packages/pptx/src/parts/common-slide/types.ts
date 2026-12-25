import type {
    DrawingBlipFill,
    DrawingColor,
    DrawingEffectList,
    DrawingFill,
    DrawingGroupShapeProperties,
    DrawingMedia,
    DrawingNonVisualConnectorProps,
    DrawingNonVisualGraphicFrameProps,
    DrawingNonVisualGroupShapeProps,
    DrawingNonVisualPictureProps,
    DrawingNonVisualProps,
    DrawingNonVisualShapeProps,
    DrawingShapeProperties,
    DrawingShapeStyle,
    DrawingTable,
    DrawingTextBody,
    DrawingTransform2D,
} from '@ooxml-inspector/drawingml';
import type { CustomerDataList } from '../shared/customer-data.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/** @public */
export type CommonSlideExtension = UnknownExtension;

/** p:cSld 的创建标识为无符号整数，与 a16:creationId 的 GUID 分开。 @public */
export type CommonSlideDataExtension =
    | { readonly type: 'creationId'; readonly uri: string; readonly val: number }
    | UnknownExtension;

/** @public */
export interface CommonSlideData {
    readonly name: string | undefined;
    readonly bg: SlideBackground | undefined;
    readonly spTree: GroupShapeObject;
    /** 控件按文档顺序排列，区分缺失与显式空列表。 */
    readonly controls: readonly SlideControl[] | undefined;
    readonly custDataLst: CustomerDataList | undefined;
    readonly extLst: readonly CommonSlideDataExtension[];
}

export const BLACK_WHITE_MODES = [
    'clr',
    'auto',
    'gray',
    'ltGray',
    'invGray',
    'grayWhite',
    'blackGray',
    'blackWhite',
    'black',
    'white',
    'hidden',
] as const;
/** @public */
export type BlackWhiteMode = (typeof BLACK_WHITE_MODES)[number];

/** @public */
export type SlideBackground =
    | {
          readonly type: 'bgPr';
          readonly bwMode: BlackWhiteMode | undefined;
          readonly shadeToTitle: boolean | undefined;
          readonly fill: DrawingFill;
          /** 直接声明的 a:effectLst，显式空列表仍保留对象。 */
          readonly effectLst: DrawingEffectList | undefined;
          readonly extLst: readonly CommonSlideExtension[];
      }
    | {
          readonly type: 'bgRef';
          readonly bwMode: BlackWhiteMode | undefined;
          readonly idx: number;
          readonly color: DrawingColor | undefined;
      };

export const PLACEHOLDER_TYPES = [
    'title',
    'body',
    'ctrTitle',
    'subTitle',
    'dt',
    'sldNum',
    'ftr',
    'hdr',
    'obj',
    'chart',
    'tbl',
    'clipArt',
    'dgm',
    'media',
    'sldImg',
    'pic',
] as const;
/** @public */
export type PlaceholderType = (typeof PLACEHOLDER_TYPES)[number];
/** @public */
export type PlaceholderOrient = 'horz' | 'vert';
/** @public */
export type PlaceholderSize = 'full' | 'half' | 'quarter';

/** @public */
export interface ModifiedExtensions {
    readonly extLst: readonly CommonSlideExtension[];
    readonly extLstMod: boolean | undefined;
}

/** @public */
export interface Placeholder extends ModifiedExtensions {
    readonly type: PlaceholderType | undefined;
    readonly orient: PlaceholderOrient | undefined;
    readonly sz: PlaceholderSize | undefined;
    readonly idx: number | undefined;
    readonly hasCustomPrompt: boolean | undefined;
}

/** 媒体书签。time 相对于媒体起点，保留时间偏移的原始写法。 @public */
export interface MediaBookmark {
    readonly name: string | undefined;
    readonly time: string | undefined;
}

/** p14:media 扩展，独立保留两种关系和时间声明，不决定播放来源。 @public */
export interface MediaExtension {
    readonly type: 'media';
    readonly uri: string;
    readonly embed: string | undefined;
    readonly link: string | undefined;
    readonly trim:
        | { readonly st: string | undefined; readonly end: string | undefined }
        | undefined;
    readonly fade:
        | { readonly in: string | undefined; readonly out: string | undefined }
        | undefined;
    readonly bmkLst: readonly MediaBookmark[] | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** p:nvPr 下的扩展条目。 @public */
export type NonVisualAppExtension =
    | MediaExtension
    | { readonly type: 'modId'; readonly uri: string; readonly val: number }
    | UnknownExtension;

/** @public */
export interface NonVisualAppProps {
    readonly isPhoto: boolean | undefined;
    readonly userDrawn: boolean | undefined;
    readonly ph: Placeholder | undefined;
    readonly media: DrawingMedia | undefined;
    readonly custDataLst: CustomerDataList | undefined;
    readonly extLst: readonly NonVisualAppExtension[];
}

interface ShapeBase extends ModifiedExtensions {
    readonly cNvPr: DrawingNonVisualProps;
    readonly nvPr: NonVisualAppProps;
}

/** @public */
export interface ShapeObject extends ShapeBase {
    readonly type: 'sp';
    readonly cNvSpPr: DrawingNonVisualShapeProps;
    readonly useBgFill: boolean | undefined;
    readonly spPr: DrawingShapeProperties;
    readonly style: DrawingShapeStyle | undefined;
    readonly txBody: DrawingTextBody | undefined;
}

/** @public */
export interface PictureObject extends ShapeBase {
    readonly type: 'pic';
    readonly cNvPicPr: DrawingNonVisualPictureProps;
    readonly blipFill: DrawingBlipFill;
    readonly spPr: DrawingShapeProperties;
    readonly style: DrawingShapeStyle | undefined;
}

/** @public */
export interface ConnectorObject extends ShapeBase {
    readonly type: 'cxnSp';
    readonly cNvCxnSpPr: DrawingNonVisualConnectorProps;
    readonly spPr: DrawingShapeProperties;
    readonly style: DrawingShapeStyle | undefined;
}

/** @public */
export interface GroupShapeObject extends ShapeBase {
    readonly type: 'grpSp';
    readonly cNvGrpSpPr: DrawingNonVisualGroupShapeProps;
    readonly grpSpPr: DrawingGroupShapeProperties;
    readonly children: readonly ShapeTreeObject[];
}

/** 画布上的控件声明，仅记录引用与预览，不加载控件。 @public */
export interface SlideControl {
    readonly spid: string | undefined;
    readonly name: string | undefined;
    readonly showAsIcon: boolean | undefined;
    readonly rId: string | undefined;
    readonly imgW: number | undefined;
    readonly imgH: number | undefined;
    readonly extLst: readonly UnknownExtension[] | undefined;
    readonly pic: PictureObject | undefined;
}

/** 嵌入或链接的 OLE 对象声明，不打开目标。 @public */
export interface SlideOleObject {
    readonly type: 'oleObj';
    readonly spid: string | undefined;
    readonly name: string | undefined;
    readonly progId: string | undefined;
    readonly showAsIcon: boolean | undefined;
    readonly rId: string | undefined;
    readonly imgW: number | undefined;
    readonly imgH: number | undefined;
    readonly source:
        | {
              readonly type: 'embed';
              readonly followColorScheme: 'none' | 'full' | 'textAndBackground' | undefined;
              readonly extLst: readonly UnknownExtension[] | undefined;
          }
        | {
              readonly type: 'link';
              readonly updateAutomatic: boolean | undefined;
              readonly extLst: readonly UnknownExtension[] | undefined;
          };
    readonly pic: PictureObject | undefined;
}

/** graphicData 内包含 OLE 对象的兼容分支，保留原始顺序。 @public */
export interface SlideOleAlternateContent {
    readonly type: 'alternateContent';
    readonly choices: readonly {
        readonly requires: string;
        readonly requiresNamespaces: readonly string[];
        readonly oleObjects: readonly (SlideOleObject | SlideOleAlternateContent)[];
    }[];
    readonly fallback:
        | { readonly oleObjects: readonly (SlideOleObject | SlideOleAlternateContent)[] }
        | undefined;
}

/**
 * SmartArt 图示的显式关系。缺少布局、快速样式或颜色属性时，保留省略并逐项记录诊断。
 * @public
 */
export interface DiagramRelIds {
    /** 图示数据。 */
    readonly dm: string;
    /** 布局定义。 */
    readonly lo: string | undefined;
    /** 快速样式。 */
    readonly qs: string | undefined;
    /** 颜色定义。 */
    readonly cs: string | undefined;
}

/** @public */
export interface SlideGraphic {
    /** a:graphicData 直接包含的 dgm:relIds，按声明顺序保留。 */
    readonly diagramRelIds: readonly DiagramRelIds[];
    readonly oleObjects: readonly (SlideOleObject | SlideOleAlternateContent)[];
    readonly uri: string;
    /** 直接内嵌的 a:tbl，不解析表格样式继承。 */
    readonly table: DrawingTable | undefined;
    readonly chartRId: string | undefined;
    readonly chartExRId: string | undefined;
}

/** @public */
export interface GraphicFrameObject extends ShapeBase {
    readonly type: 'graphicFrame';
    readonly cNvGraphicFramePr: DrawingNonVisualGraphicFrameProps;
    readonly bwMode: BlackWhiteMode | undefined;
    readonly xfrm: DrawingTransform2D;
    readonly graphic: SlideGraphic;
}

/** @public */
export interface ContentPartObject {
    readonly type: 'contentPart';
    readonly rId: string;
}

/** @public */
export interface AlternateContentFallback {
    readonly objects: readonly ShapeTreeObject[];
}

/** @public */
export interface AlternateContentChoice {
    readonly objects: readonly ShapeTreeObject[];
    readonly requires: string;
    readonly requiresNamespaces: readonly string[];
}

/** @public */
export interface AlternateContentObject {
    readonly type: 'alternateContent';
    readonly choices: readonly AlternateContentChoice[];
    readonly fallback: AlternateContentFallback | undefined;
}

/** @public */
export type ShapeTreeObject =
    | ShapeObject
    | PictureObject
    | ConnectorObject
    | GroupShapeObject
    | GraphicFrameObject
    | ContentPartObject
    | AlternateContentObject;
