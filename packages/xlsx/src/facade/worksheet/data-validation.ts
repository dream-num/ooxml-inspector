import { parseWorksheetSqref, parseX14DataValidationSqref } from '../../common/cell-ref.js';
import { X12AC_NS } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import type {
    DataValidation,
    DataValidationErrorStyle,
    DataValidationImeMode,
    DataValidationOperator,
    DataValidationType,
    X14DataValidation,
} from '../../parts/worksheet/index.js';
import type { WorksheetFacadeHost } from './entities.js';
import { FRange } from './range.js';

/**
 * 标准与 x14 数据验证的公共字段。按 ECMA-376 §18.3.1.32 和 MS-XLSX §2.6.5 补全默认值。
 * @public
 */
export interface FDataValidationBase {
    /** 标准规则的 sqref 属性或 x14 规则的 xm:sqref 文本。 */
    readonly sqref: string;
    /** 按 sqref 声明顺序排列的作用区域。标准规则的整行、整列简写展开至网格边界，坐标不含绝对标记，x14 的 #REF! 对应空数组。 */
    readonly ranges: readonly FRange[];
    readonly uid: string | undefined;
    /** 省略时为 'none'。 */
    readonly type: DataValidationType;
    /** 省略时为 'between'。 */
    readonly operator: DataValidationOperator;
    /** 省略时为 'stop'。 */
    readonly errorStyle: DataValidationErrorStyle;
    /** 省略时为 'noControl'。 */
    readonly imeMode: DataValidationImeMode;
    /** 省略时为 false。 */
    readonly allowBlank: boolean;
    /** 保留 OOXML 布尔值，不取反，省略时为 false。 */
    readonly showDropDown: boolean;
    /** 省略时为 false。 */
    readonly showInputMessage: boolean;
    /** 省略时为 false。 */
    readonly showErrorMessage: boolean;
    readonly errorTitle: string | undefined;
    readonly error: string | undefined;
    readonly promptTitle: string | undefined;
    readonly prompt: string | undefined;
    /** 标准规则折叠兼容性分支后的 formula1 或 x14:formula1 内的 xm:f 文本。 */
    readonly formula1: string | undefined;
    /** 标准规则折叠兼容性分支后的 formula2 或 x14:formula2 内的 xm:f 文本。 */
    readonly formula2: string | undefined;
    /** 标准规则折叠兼容性分支后或 x14 规则直接声明的 x12ac:list 文本，保留引号。 */
    readonly list: string | undefined;
}

/**
 * 单条数据验证的语义视图，按 source 区分原始规则。
 * @public
 */
export type FDataValidation =
    | (FDataValidationBase & { readonly source: 'standard'; readonly partModel: DataValidation })
    | (FDataValidationBase & { readonly source: 'x14'; readonly partModel: X14DataValidation });

export function buildDataValidations(host: WorksheetFacadeHost): readonly FDataValidation[] {
    const worksheet = host.rawWorksheet;
    const rules: FDataValidation[] = [];
    for (const dv of worksheet.dataValidations?.dataValidations ?? []) {
        const alt = dv.alternateContent;
        const effective =
            alt?.choices.find((choice) =>
                choice.requiresNamespaces.every(
                    (ns) => ns === host.worksheetNamespace || ns === X12AC_NS,
                ),
            ) ?? alt?.fallback;
        rules.push({
            ...commonFields(host, dv),
            source: 'standard',
            partModel: dv,
            formula1: effective?.formula1 ?? dv.formula1,
            formula2: effective?.formula2 ?? dv.formula2,
            list: effective?.list ?? dv.list,
        });
    }
    for (const ext of worksheet.extLst) {
        if (ext.type !== 'dataValidations') continue;
        for (const dv of ext.dataValidations) {
            rules.push({
                ...commonFields(host, dv),
                source: 'x14',
                partModel: dv,
                formula1: dv.formula1?.f,
                formula2: dv.formula2?.f,
                list: dv.list,
            });
        }
    }
    return rules;
}

function commonFields(host: WorksheetFacadeHost, dv: DataValidation | X14DataValidation) {
    const standard = typeof dv.sqref === 'string';
    const sqref = standard ? dv.sqref : dv.sqref.text;
    const ranges = standard
        ? parseWorksheetSqref(sqref)?.ranges
        : parseX14DataValidationSqref(sqref);
    if (!ranges) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid data validation sqref ${JSON.stringify(sqref)} in ${host.path}`,
            { path: host.path, cellRef: sqref },
        );
    }
    return {
        sqref,
        ranges: ranges.map((r) => new FRange(host, r.startRow, r.startCol, r.endRow, r.endCol)),
        uid: dv.uid,
        type: dv.type ?? 'none',
        operator: dv.operator ?? 'between',
        errorStyle: dv.errorStyle ?? 'stop',
        imeMode: dv.imeMode ?? 'noControl',
        allowBlank: dv.allowBlank ?? false,
        showDropDown: dv.showDropDown ?? false,
        showInputMessage: dv.showInputMessage ?? false,
        showErrorMessage: dv.showErrorMessage ?? false,
        errorTitle: dv.errorTitle,
        error: dv.error,
        promptTitle: dv.promptTitle,
        prompt: dv.prompt,
    };
}
