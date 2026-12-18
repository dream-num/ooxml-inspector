import type {
    DrawingBlipFill,
    DrawingColor,
    DrawingFill,
    DrawingGroupShapeProperties,
    DrawingNonVisualProps,
    DrawingShapeProperties,
    DrawingTextBody,
    DrawingTransform2D,
} from '@ooxml-inspector/drawingml';
import type { UnknownExtension } from '../shared/ext-lst.js';

export type CommonSlideExtension = UnknownExtension;

export interface CommonSlideData {
    readonly name: string | undefined;
    readonly bg: SlideBackground | undefined;
    readonly spTree: GroupShapeObject;
    readonly extLst: readonly CommonSlideExtension[];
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
export type BlackWhiteMode = (typeof BLACK_WHITE_MODES)[number];

export type SlideBackground =
    | {
          readonly type: 'bgPr';
          readonly bwMode: BlackWhiteMode | undefined;
          readonly shadeToTitle: boolean | undefined;
          readonly fill: DrawingFill;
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
export type PlaceholderType = (typeof PLACEHOLDER_TYPES)[number];
export type PlaceholderOrient = 'horz' | 'vert';
export type PlaceholderSize = 'full' | 'half' | 'quarter';

export interface ModifiedExtensions {
    readonly extLst: readonly CommonSlideExtension[];
    readonly extLstMod: boolean | undefined;
}

export interface Placeholder extends ModifiedExtensions {
    readonly type: PlaceholderType | undefined;
    readonly orient: PlaceholderOrient | undefined;
    readonly sz: PlaceholderSize | undefined;
    readonly idx: number | undefined;
    readonly hasCustomPrompt: boolean | undefined;
}

export interface NonVisualAppProps {
    readonly isPhoto: boolean | undefined;
    readonly userDrawn: boolean | undefined;
    readonly ph: Placeholder | undefined;
    readonly extLst: readonly CommonSlideExtension[];
}

interface ShapeBase extends ModifiedExtensions {
    readonly cNvPr: DrawingNonVisualProps;
    readonly nvPr: NonVisualAppProps;
}

export interface ShapeObject extends ShapeBase {
    readonly type: 'sp';
    readonly useBgFill: boolean | undefined;
    readonly txBox: boolean | undefined;
    readonly spPr: DrawingShapeProperties;
    readonly txBody: DrawingTextBody | undefined;
}

export interface PictureObject extends ShapeBase {
    readonly type: 'pic';
    readonly blipFill: DrawingBlipFill;
    readonly spPr: DrawingShapeProperties;
}

export interface ConnectorObject extends ShapeBase {
    readonly type: 'cxnSp';
    readonly spPr: DrawingShapeProperties;
}

export interface GroupShapeObject extends ShapeBase {
    readonly type: 'grpSp';
    readonly grpSpPr: DrawingGroupShapeProperties;
    readonly children: readonly ShapeTreeObject[];
}

export interface SlideGraphic {
    readonly uri: string;
    readonly chartRId: string | undefined;
    readonly chartExRId: string | undefined;
}

export interface GraphicFrameObject extends ShapeBase {
    readonly type: 'graphicFrame';
    readonly bwMode: BlackWhiteMode | undefined;
    readonly xfrm: DrawingTransform2D;
    readonly graphic: SlideGraphic;
}

export interface ContentPartObject {
    readonly type: 'contentPart';
    readonly rId: string;
}

export interface AlternateContentFallback {
    readonly objects: readonly ShapeTreeObject[];
}

export interface AlternateContentChoice {
    readonly objects: readonly ShapeTreeObject[];
    readonly requires: string;
    readonly requiresNamespaces: readonly string[];
}

export interface AlternateContentObject {
    readonly type: 'alternateContent';
    readonly choices: readonly AlternateContentChoice[];
    readonly fallback: AlternateContentFallback | undefined;
}

export type ShapeTreeObject =
    | ShapeObject
    | PictureObject
    | ConnectorObject
    | GroupShapeObject
    | GraphicFrameObject
    | ContentPartObject
    | AlternateContentObject;
