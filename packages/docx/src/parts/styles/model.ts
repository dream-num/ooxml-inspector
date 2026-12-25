import type { XmlPartModel } from '../../common/namespace.js';
import type { ParagraphProperties } from '../shared/paragraph-props.js';
import type { RunProperties } from '../shared/run-props.js';
import type {
    TableCellProperties,
    TableProperties,
    TableRowProperties,
} from '../shared/table-props.js';

/**
 * 文档默认属性。分别保留两层容器的省略态。
 * @public
 */
export interface DocumentDefaults {
    readonly rPrDefault: { readonly rPr: RunProperties | undefined } | undefined;
    readonly pPrDefault: { readonly pPr: ParagraphProperties | undefined } | undefined;
}

/**
 * 潜在样式的默认行为与按名称指定的例外，未合并二者。
 * @public
 */
export interface LatentStyles {
    readonly count: number | string | undefined;
    readonly defLockedState: boolean | undefined;
    readonly defUIPriority: number | string | undefined;
    readonly defSemiHidden: boolean | undefined;
    readonly defUnhideWhenUsed: boolean | undefined;
    readonly defQFormat: boolean | undefined;
    readonly lsdExceptions: readonly {
        readonly name: string;
        readonly locked: boolean | undefined;
        readonly uiPriority: number | string | undefined;
        readonly semiHidden: boolean | undefined;
        readonly unhideWhenUsed: boolean | undefined;
        readonly qFormat: boolean | undefined;
    }[];
}

export interface StyleProperties {
    readonly pPr: ParagraphProperties | undefined;
    readonly rPr: RunProperties | undefined;
    readonly tblPr: TableProperties | undefined;
    readonly trPr: TableRowProperties | undefined;
    readonly tcPr: TableCellProperties | undefined;
}

export const TABLE_REGIONS = [
    'wholeTable',
    'firstRow',
    'lastRow',
    'firstCol',
    'lastCol',
    'band1Vert',
    'band2Vert',
    'band1Horz',
    'band2Horz',
    'neCell',
    'nwCell',
    'seCell',
    'swCell',
] as const;

/**
 * w:tblStylePr 为指定表格区域声明的条件样式。
 * @public
 */
export interface TableStyleProperties extends StyleProperties {
    readonly type: (typeof TABLE_REGIONS)[number];
}

/**
 * w:style 原始声明。省略的类型与标识保留为 undefined，样式引用不解引用。
 * @public
 */
export interface StyleDefinition extends StyleProperties {
    readonly type: 'paragraph' | 'character' | 'table' | 'numbering' | undefined;
    readonly styleId: string | undefined;
    readonly default: boolean | undefined;
    readonly customStyle: boolean | undefined;
    readonly name: string | undefined;
    readonly aliases: string | undefined;
    readonly basedOn: string | undefined;
    readonly next: string | undefined;
    readonly link: string | undefined;
    readonly uiPriority: number | string | undefined;
    readonly semiHidden: boolean | undefined;
    readonly unhideWhenUsed: boolean | undefined;
    readonly qFormat: boolean | undefined;
    readonly locked: boolean | undefined;
    readonly tblStylePr: readonly TableStyleProperties[];
}

/**
 * 样式定义 Part（w:styles）。按文档顺序保留重复标识和同类型的多个默认样式。
 * @public
 */
export interface StylesPart extends XmlPartModel {
    readonly docDefaults: DocumentDefaults | undefined;
    readonly latentStyles: LatentStyles | undefined;
    readonly styles: readonly StyleDefinition[];
}
