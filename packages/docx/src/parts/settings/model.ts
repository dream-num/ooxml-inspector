import type { XmlPartModel } from '../../common/namespace.js';
import type {
    DocumentEndnoteProperties,
    DocumentFootnoteProperties,
} from '../shared/note-props.js';

/**
 * w:compatSetting 的三项可选字符串，不解释应用定义的值。
 * @public
 */
export interface CompatSetting {
    readonly name: string | undefined;
    readonly uri: string | undefined;
    readonly val: string | undefined;
}

/**
 * w:documentProtection 的声明。保留两组独立的保护参数，不验证密码或推导保护状态。
 * @public
 */
export interface DocumentProtection {
    readonly edit: 'none' | 'readOnly' | 'comments' | 'trackedChanges' | 'forms' | undefined;
    readonly formatting: boolean | undefined;
    readonly enforcement: boolean | undefined;
    readonly algorithmName: string | undefined;
    readonly hashValue: string | undefined;
    readonly saltValue: string | undefined;
    readonly spinCount: number | string | undefined;
    /** 以下属性仅适用于 Transitional。 */
    readonly cryptProviderType: 'rsaAES' | 'rsaFull' | 'custom' | undefined;
    readonly cryptAlgorithmClass: 'hash' | 'custom' | undefined;
    readonly cryptAlgorithmType: 'typeAny' | 'custom' | undefined;
    readonly cryptAlgorithmSid: number | string | undefined;
    readonly cryptSpinCount: number | string | undefined;
    readonly cryptProvider: string | undefined;
    readonly algIdExt: string | undefined;
    readonly algIdExtSource: string | undefined;
    readonly cryptProviderTypeExt: string | undefined;
    readonly cryptProviderTypeExtSource: string | undefined;
    readonly hash: string | undefined;
    readonly salt: string | undefined;
}

/**
 * 文档设置 Part（w:settings）。省略的设置不补应用默认值。
 * @public
 */
export interface SettingsPart extends XmlPartModel {
    readonly zoom:
        | {
              readonly val: 'none' | 'fullPage' | 'bestFit' | 'textFit' | undefined;
              /** 保留百分号后缀，Transitional 的裸整数以整个百分点计。 */
              readonly percent: number | string | undefined;
          }
        | undefined;
    readonly trackRevisions: boolean | undefined;
    readonly documentProtection: DocumentProtection | undefined;
    /** 裸整数以 1/20 磅计，带单位的长度保留字面量。 */
    readonly defaultTabStop: number | string | undefined;
    readonly evenAndOddHeaders: boolean | undefined;
    readonly footnotePr?: DocumentFootnoteProperties;
    readonly endnotePr?: DocumentEndnoteProperties;
    /** 显式空容器保留空数组，重复项按原顺序保留。 */
    readonly compat: { readonly compatSettings: readonly CompatSetting[] } | undefined;
}
