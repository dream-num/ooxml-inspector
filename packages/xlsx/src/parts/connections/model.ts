import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/**
 * 数据库连接与命令声明（§18.13.3）。连接串可能含敏感信息。
 * @public
 */
export interface ConnectionDbPr {
    readonly connection: string;
    readonly command: string | undefined;
    readonly serverCommand: string | undefined;
    readonly commandType: number | undefined;
}

/**
 * OLAP 连接设置（§18.13.5）。保留本地连接串和服务器格式开关。
 * @public
 */
export interface ConnectionOlapPr {
    readonly local: boolean | undefined;
    readonly localConnection: string | undefined;
    readonly localRefresh: boolean | undefined;
    readonly sendLocale: boolean | undefined;
    readonly rowDrillCount: number | undefined;
    readonly serverFill: boolean | undefined;
    readonly serverNumberFormat: boolean | undefined;
    readonly serverFont: boolean | undefined;
    readonly serverFontColor: boolean | undefined;
}

/**
 * Web 查询的表项。m 为空位，s 指定名称，x 指定索引（§18.13.4、§18.13.8–9）。
 * @public
 */
export type ConnectionWebTable =
    | { readonly type: 'm' }
    | { readonly type: 's'; readonly v: string }
    | { readonly type: 'x'; readonly v: number };

/**
 * Web 查询的表列表，保留声明计数和各类表项的原始顺序。
 * @public
 */
export interface ConnectionWebTables {
    readonly count: number | undefined;
    readonly items: readonly ConnectionWebTable[];
}

/**
 * Web 查询设置（§18.13.13）。仅保留请求声明，不访问 URL。
 * @public
 */
export interface ConnectionWebPr {
    readonly xml: boolean | undefined;
    readonly sourceData: boolean | undefined;
    readonly parsePre: boolean | undefined;
    readonly consecutive: boolean | undefined;
    readonly firstRow: boolean | undefined;
    readonly xl97: boolean | undefined;
    readonly textDates: boolean | undefined;
    readonly xl2000: boolean | undefined;
    readonly url: string | undefined;
    readonly post: string | undefined;
    readonly htmlTables: boolean | undefined;
    readonly htmlFormat: 'none' | 'rtf' | 'all' | undefined;
    readonly editPage: string | undefined;
    readonly tables: ConnectionWebTables | undefined;
}

/**
 * 查询参数声明（§18.13.6）。单元格表达式与显式常量分别保留，不选择实际取值。
 * @public
 */
export interface ConnectionParameter {
    readonly name: string | undefined;
    readonly sqlType: number | undefined;
    readonly parameterType: 'prompt' | 'value' | 'cell' | undefined;
    readonly refreshOnChange: boolean | undefined;
    readonly prompt: string | undefined;
    readonly boolean: boolean | undefined;
    /** xsd:double 的 INF、-INF、NaN 分别对应正无穷、负无穷和 NaN。 */
    readonly double: number | undefined;
    readonly integer: number | undefined;
    readonly string: string | undefined;
    readonly cell: string | undefined;
}

/**
 * 查询参数集合（§18.13.7），保留声明计数和参数顺序。
 * @public
 */
export interface ConnectionParameters {
    readonly count: number | undefined;
    readonly items: readonly ConnectionParameter[];
}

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
 * 工作簿连接的通用设置、数据源声明及查询参数（§18.13.1）。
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
    readonly dbPr: ConnectionDbPr | undefined;
    readonly olapPr: ConnectionOlapPr | undefined;
    readonly webPr: ConnectionWebPr | undefined;
    readonly textPr: ConnectionTextPr | undefined;
    readonly parameters: ConnectionParameters | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 工作簿的连接 Part（ECMA-376 Part 1 §12.3.4）。只读文件声明，不执行命令或刷新数据。
 * @public
 */
export interface ConnectionsPart extends XmlPartModel {
    readonly connections: readonly Connection[];
}
