import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import type { Dxf } from '../styles/dxfs.js';

/** 富值数组部件（[MS-XLSX] §2.1.12）。按文件顺序保留扁平值列表，不重排为矩阵。 @public */
export interface RichValueArrayPart extends XmlPartModel {
    readonly count: number;
    readonly a: readonly RichValueArray[];
    readonly extLst: readonly UnknownExtension[];
}

/** 单个富值数组。c 与值的 t 省略时保留 undefined。 @public */
export interface RichValueArray {
    readonly r: number;
    readonly c: number | undefined;
    readonly v: readonly {
        readonly t: 'd' | 'i' | 'b' | 'e' | 's' | 'r' | 'a' | undefined;
        readonly value: string;
    }[];
}

/** 辅助属性包的结构表（§2.1.15）。同一结构中的键名区分大小写。 @public */
export interface SupportingPropertyBagStructurePart extends XmlPartModel {
    readonly count: number;
    readonly s: readonly { readonly k: readonly SupportingPropertyBagKey[] }[];
    readonly extLst: readonly UnknownExtension[];
}

/** 辅助属性包键（§2.6.193）。 @public */
export interface SupportingPropertyBagKey {
    readonly n: string;
    readonly t: 'd' | 'i' | 'b' | 's' | 'spb' | 'spba' | undefined;
}

/** 辅助属性包数组（§2.6.189）。数组项的类型由各项声明。 @public */
export interface SupportingPropertyBagArray {
    readonly count: number;
    readonly v: readonly {
        readonly t: 'd' | 'i' | 'b' | 's' | 'spb' | undefined;
        readonly value: string;
    }[];
}

/** 辅助属性包（§2.6.188）。保留结构索引和解码后的有序值。 @public */
export interface SupportingPropertyBag {
    readonly s: number;
    readonly v: readonly string[];
}

/** 辅助属性包数据部件（§2.1.14）。数组表和数据表各自声明计数和扩展。 @public */
export interface SupportingPropertyBagDataPart extends XmlPartModel {
    readonly spbArrays:
        | {
              readonly count: number;
              readonly a: readonly SupportingPropertyBagArray[];
              readonly extLst: readonly UnknownExtension[];
          }
        | undefined;
    /** 必需的 spbData 在存在替代分支且没有直接声明时为 undefined。 */
    readonly spbData:
        | {
              readonly count: number;
              readonly spb: readonly SupportingPropertyBag[];
              readonly extLst: readonly UnknownExtension[];
          }
        | undefined;
}

/** 富值样式（§2.6.170）。属性值为 xsd:string，保留原文本。 @public */
export interface RichStyle {
    readonly dxfid: number | undefined;
    readonly rpv: readonly { readonly i: number; readonly value: string }[];
}

/** 富值样式表（§2.1.13），其中的差量格式表独立于工作簿样式表。 @public */
export interface RichStylesPart extends XmlPartModel {
    readonly dxfs:
        | {
              readonly count: number | undefined;
              readonly dxf: readonly Dxf[];
          }
        | undefined;
    readonly richProperties: readonly { readonly n: string; readonly t: 'b' | 'n' | 'i' | 's' }[];
    readonly richStyles: readonly RichStyle[];
    readonly extLst: readonly UnknownExtension[];
}

/** 网络图片支持数据（§2.1.20）。仅记录关系 ID，不解析或访问地址。 @public */
export interface RichValueWebImagePart extends XmlPartModel {
    readonly webImageSrd: readonly RichValueWebImage[];
    readonly extLst: readonly UnknownExtension[];
}

/** 单条网络图片声明（§2.6.217）。 @public */
export interface RichValueWebImage {
    /** 必需的 address 在存在替代分支且没有直接声明时为 undefined。 */
    readonly address: { readonly rId: string } | undefined;
    readonly moreImagesAddress: { readonly rId: string } | undefined;
    readonly blip: { readonly rId: string } | undefined;
}
