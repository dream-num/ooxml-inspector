import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/**
 * 富值数据（[MS-XLSX] §2.1.10）。条目按文件顺序排列，不解引用结构或元数据。
 * @public
 */
export interface RichValueDataPart extends XmlPartModel {
    readonly count: number;
    readonly rv: readonly RichValue[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 单个富值（[MS-XLSX] §2.6.175）。保留结构索引与回退声明。
 * @public
 */
export interface RichValue {
    readonly s: number;
    readonly fb:
        | { readonly t: 'b' | 'n' | 'e' | 's' | undefined; readonly value: string }
        | undefined;
    /** 各项仅做 ST_Xstring 解码，不按结构键转换为数值或其他类型。 */
    readonly v: readonly string[];
}

/**
 * 富值结构列表（[MS-XLSX] §2.1.11）。
 * @public
 */
export interface RichValueStructurePart extends XmlPartModel {
    readonly count: number;
    readonly s: readonly RichValueStructure[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 富值类型名与有序键声明（[MS-XLSX] §2.6.180）。
 * @public
 */
export interface RichValueStructure {
    readonly t: string;
    readonly k: readonly RichValueKey[];
}

/**
 * 结构中的键名与值类型（[MS-XLSX] §2.6.163、§2.7.35）。省略 t 时不补默认值。
 * @public
 */
export interface RichValueKey {
    readonly n: string;
    readonly t: 'd' | 'i' | 'b' | 'e' | 's' | 'r' | 'a' | 'spb' | undefined;
}

/**
 * 富值类型信息（[MS-XLSX] §2.1.16）。全局和各类型声明独立，不合并标志。
 * @public
 */
export interface RichValueTypesPart extends XmlPartModel {
    readonly global: RichValueGlobalType | undefined;
    readonly types: readonly RichValueType[] | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 全局富值键标志（[MS-XLSX] §2.6.179）。
 * @public
 */
export interface RichValueGlobalType {
    readonly keyFlags: readonly RichValueReservedKey[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 单个富值类型的标志声明（[MS-XLSX] §2.6.182）。
 * @public
 */
export interface RichValueType extends RichValueGlobalType {
    readonly name: string;
}

/**
 * 保留键及其有序标志（[MS-XLSX] §2.6.184–185）。
 * @public
 */
export interface RichValueReservedKey {
    readonly name: string;
    readonly flag: readonly { readonly name: string; readonly value: boolean }[];
}

/**
 * 富值属性关系表（[MS-XLSX] §2.1.21）。按声明顺序保留关系 ID，不读取目标。
 * @public
 */
export interface RichValueRelsPart extends XmlPartModel {
    readonly rel: readonly { readonly rId: string }[];
    readonly extLst: readonly UnknownExtension[];
}
