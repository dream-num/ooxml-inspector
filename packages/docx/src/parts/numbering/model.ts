import type { XmlPartModel } from '../../common/namespace.js';
import type { ParagraphProperties } from '../shared/paragraph-props.js';
import type { RunProperties } from '../shared/run-props.js';
import type { NUMBER_FORMATS } from '../shared/section-props.js';

/**
 * 抽象定义或实例覆盖中的 w:lvl，不补全起值、编号格式或对齐方式。
 * @public
 */
export interface NumberingLevel {
    readonly ilvl: number | string;
    /** 四字节十六进制模板代码。 */
    readonly tplc: string | undefined;
    readonly tentative: boolean | undefined;
    readonly start: number | string | undefined;
    readonly numFmt: (typeof NUMBER_FORMATS)[number] | undefined;
    /** w:numFmt 上的自定义 w:format。 */
    readonly format: string | undefined;
    readonly lvlRestart: number | string | undefined;
    readonly pStyle: string | undefined;
    readonly isLgl: boolean | undefined;
    readonly suff: 'tab' | 'space' | 'nothing' | undefined;
    /** 原样保留占位符和 w:null，不展开编号文本。 */
    readonly lvlText:
        | { readonly val: string | undefined; readonly isNull: boolean | undefined }
        | undefined;
    readonly lvlPicBulletId: number | string | undefined;
    readonly lvlJc: ParagraphProperties['jc'];
    readonly pPr: ParagraphProperties | undefined;
    readonly rPr: RunProperties | undefined;
}

/**
 * w:abstractNum。级别按声明顺序保留，不按 ilvl 重排。
 * @public
 */
export interface AbstractNum {
    readonly abstractNumId: number | string;
    readonly nsid: string | undefined;
    readonly multiLevelType: 'singleLevel' | 'multilevel' | 'hybridMultilevel' | undefined;
    readonly tmpl: string | undefined;
    readonly name: string | undefined;
    readonly styleLink: string | undefined;
    readonly numStyleLink: string | undefined;
    readonly levels: readonly NumberingLevel[];
}

/**
 * w:lvlOverride。父子各自的 ilvl 独立保留。
 * @public
 */
export interface LevelOverride {
    readonly ilvl: number | string;
    readonly startOverride: number | string | undefined;
    readonly lvl: NumberingLevel | undefined;
}

/**
 * w:num。保留抽象定义引用，不检查目标是否存在。
 * @public
 */
export interface NumberingInstance {
    /** 规范必填。缺失时保留 undefined 并记录 MISSING_REQUIRED_ATTRIBUTE。 */
    readonly numId: number | string | undefined;
    readonly abstractNumId: number | string;
    readonly levelOverrides: readonly LevelOverride[];
}

/**
 * 编号定义 Part（w:numbering）。图片项目符号的绘图载荷可通过 xmlDocument() 检查。
 * @public
 */
export interface NumberingPart extends XmlPartModel {
    readonly numPicBullets: readonly { readonly numPicBulletId: number | string }[];
    readonly abstractNums: readonly AbstractNum[];
    readonly instances: readonly NumberingInstance[];
    readonly numIdMacAtCleanup: number | string | undefined;
}
