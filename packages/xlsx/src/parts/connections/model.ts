import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/**
 * 文本导入的单个字段（§18.13.10）。
 * @public
 */
export interface ConnectionTextField {
    readonly type:
        | 'general'
        | 'text'
        | 'MDY'
        | 'DMY'
        | 'YMD'
        | 'MYD'
        | 'DYM'
        | 'YDM'
        | 'skip'
        | 'EMD'
        | undefined;
    /** 定宽字段的起始字符位置，从 0 开始。 */
    readonly position: number | undefined;
}

/**
 * 文本字段集合，声明计数和实际字段数分别保留（§18.13.11）。
 * @public
 */
export interface ConnectionTextFields {
    readonly count: number | undefined;
    readonly fields: readonly ConnectionTextField[];
}

/**
 * 文本导入设置（§18.13.12）。
 * @public
 */
export interface ConnectionTextPr {
    readonly prompt: boolean | undefined;
    readonly fileType: 'mac' | 'win' | 'dos' | 'lin' | 'other' | undefined;
    /** 仅 Transitional。 */
    readonly codePage: number | undefined;
    readonly characterSet: string | undefined;
    readonly firstRow: number | undefined;
    readonly sourceFile: string | undefined;
    readonly delimited: boolean | undefined;
    readonly decimal: string | undefined;
    readonly thousands: string | undefined;
    readonly tab: boolean | undefined;
    readonly space: boolean | undefined;
    readonly comma: boolean | undefined;
    readonly semicolon: boolean | undefined;
    readonly consecutive: boolean | undefined;
    readonly qualifier: 'doubleQuote' | 'singleQuote' | 'none' | undefined;
    readonly delimiter: string | undefined;
    readonly textFields: ConnectionTextFields | undefined;
}

/**
 * 工作簿连接的通用设置与文本导入声明（§18.13.1）。
 * @public
 */
export interface Connection {
    readonly id: number;
    readonly sourceFile: string | undefined;
    readonly odcFile: string | undefined;
    readonly keepAlive: boolean | undefined;
    /** 自动刷新间隔，单位为分钟。 */
    readonly interval: number | undefined;
    readonly name: string | undefined;
    readonly description: string | undefined;
    readonly type: number | undefined;
    readonly reconnectionMethod: number | undefined;
    /** 上次刷新时记录的版本号。 */
    readonly refreshedVersion: number;
    readonly minRefreshableVersion: number | undefined;
    readonly savePassword: boolean | undefined;
    readonly new: boolean | undefined;
    readonly deleted: boolean | undefined;
    readonly onlyUseConnectionFile: boolean | undefined;
    readonly background: boolean | undefined;
    readonly refreshOnLoad: boolean | undefined;
    readonly saveData: boolean | undefined;
    readonly credentials: 'integrated' | 'none' | 'stored' | 'prompt' | undefined;
    readonly singleSignOnId: string | undefined;
    /** 去除首尾 XML 空白的 xr16:uid。 */
    readonly uid: string | undefined;
    readonly textPr: ConnectionTextPr | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 工作簿的连接 Part（ECMA-376 Part 1 §12.3.4）。其他数据源设置和参数可通过 `xmlDocument()` 查看。
 * @public
 */
export interface ConnectionsPart extends XmlPartModel {
    readonly connections: readonly Connection[];
}
