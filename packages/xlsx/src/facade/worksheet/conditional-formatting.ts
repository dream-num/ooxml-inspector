import { parseSqref, parseWorksheetSqref } from '../../common/cell-ref.js';
import { XlsxError } from '../../errors.js';
import type {
    CfRule,
    CfType,
    ConditionalFormatting,
    ConditionalFormattingOperator,
    TimePeriod,
    X14CfRule,
    X14ConditionalFormatting,
} from '../../parts/worksheet/index.js';
import type { FDifferentialStyle } from '../style.js';
import type { WorksheetFacadeHost } from './entities.js';
import { FRange } from './range.js';

/**
 * 标准与 x14 条件格式规则的公共字段。按 ECMA-376 §18.3.1.10 与 MS-XLSX §2.6.27 补全默认值。
 * @public
 */
export interface FConditionalFormattingRuleBase {
    readonly priority: number;
    readonly type: CfType | undefined;
    /** 省略时为 false。 */
    readonly stopIfTrue: boolean;
    /** 省略时为 true。 */
    readonly aboveAverage: boolean;
    /** 省略时为 false。 */
    readonly percent: boolean;
    /** 省略时为 false。 */
    readonly bottom: boolean;
    /** 省略时为 false。 */
    readonly equalAverage: boolean;
    readonly operator: ConditionalFormattingOperator | undefined;
    readonly text: string | undefined;
    readonly timePeriod: TimePeriod | undefined;
    readonly rank: number | undefined;
    readonly stdDev: number | undefined;
    /** 标准 cfRule.formulas 或 x14:cfRule.f 的统一只读数组。 */
    readonly formulas: readonly string[];
    /**
     * 按需解引用标准规则的 dxfId 或封装内联 x14:dxf。未声明格式时返回 undefined。
     * 标准规则引用越界或缺少样式表时抛出 INVALID_STYLES。
     */
    style(): FDifferentialStyle | undefined;
}

/**
 * 单条条件格式规则的语义视图，按 source 区分标准规则与独立 x14 规则。
 * @public
 */
export type FConditionalFormattingRule =
    | (FConditionalFormattingRuleBase & {
          readonly source: 'standard';
          readonly dxfId: number | undefined;
          /** 按 GUID 忽略大小写配对的补充型 x14 规则（无 priority）。 */
          readonly x14Extension: X14CfRule | undefined;
          readonly partModel: CfRule;
      })
    | (FConditionalFormattingRuleBase & {
          readonly source: 'x14';
          readonly id: string | undefined;
          readonly partModel: X14CfRule;
      });

/**
 * 标准与 x14 条件格式区域块的公共字段。
 * @public
 */
export interface FConditionalFormattingBase {
    /** 标准块的 sqref 属性或 x14 块的 xm:sqref 文本。 */
    readonly sqref: string | undefined;
    /** 按声明顺序排列的作用区域，标准块的整行、整列简写展开至网格边界，坐标不含绝对标记。省略 sqref 时为空数组。 */
    readonly ranges: readonly FRange[];
    /** 省略时为 false（ECMA-376 §18.3.1.18）。 */
    readonly pivot: boolean;
    readonly rules: readonly FConditionalFormattingRule[];
}

/**
 * 条件格式区域块的语义视图，按 source 区分标准块与独立 x14 块。
 * @public
 */
export type FConditionalFormatting =
    | (FConditionalFormattingBase & {
          readonly source: 'standard';
          readonly partModel: ConditionalFormatting;
      })
    | (FConditionalFormattingBase & {
          readonly source: 'x14';
          readonly partModel: X14ConditionalFormatting;
      });

export function buildConditionalFormattings(
    host: WorksheetFacadeHost,
): readonly FConditionalFormatting[] {
    const worksheet = host.rawWorksheet;
    const supplements = new Map<string, X14CfRule>();
    const independent: FConditionalFormatting[] = [];
    for (const ext of worksheet.extLst) {
        if (ext.type !== 'conditionalFormattings') continue;
        for (const block of ext.conditionalFormattings) {
            const rules: FConditionalFormattingRule[] = [];
            for (const rule of block.cfRules) {
                if (rule.priority === undefined) {
                    const key = rule.id?.toUpperCase();
                    if (key !== undefined && !supplements.has(key)) supplements.set(key, rule);
                    continue;
                }
                rules.push({
                    ...commonFields(rule),
                    source: 'x14',
                    partModel: rule,
                    priority: rule.priority,
                    id: rule.id,
                    formulas: rule.f,
                    style: () => rule.dxf && host.resolveInlineDifferentialStyle(rule.dxf),
                });
            }
            if (rules.length) {
                independent.push({
                    ...region(host, block),
                    source: 'x14',
                    partModel: block,
                    rules,
                });
            }
        }
    }

    const standard = worksheet.conditionalFormattings.map(
        (block): FConditionalFormatting => ({
            ...region(host, block),
            source: 'standard',
            partModel: block,
            rules: block.cfRules.map((rule): FConditionalFormattingRule => {
                const id = rule.extLst.find((e) => e.type === 'cfRuleId')?.id;
                return {
                    ...commonFields(rule),
                    source: 'standard',
                    partModel: rule,
                    priority: rule.priority,
                    dxfId: rule.dxfId,
                    x14Extension: id === undefined ? undefined : supplements.get(id.toUpperCase()),
                    formulas: rule.formulas,
                    style: () =>
                        rule.dxfId === undefined
                            ? undefined
                            : host.resolveDifferentialStyle(rule.dxfId),
                };
            }),
        }),
    );
    return standard.concat(independent);
}

function region(
    host: WorksheetFacadeHost,
    block: ConditionalFormatting | X14ConditionalFormatting,
) {
    const { pivot } = block;
    const standard = typeof block.sqref === 'string';
    const sqref = standard ? block.sqref : block.sqref?.text;
    if (sqref === undefined) return { sqref, pivot: pivot ?? false, ranges: [] };
    const ranges = standard ? parseWorksheetSqref(sqref)?.ranges : parseSqref(sqref);
    if (!ranges) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid conditional formatting sqref ${JSON.stringify(sqref)} in ${host.path}`,
            { path: host.path, cellRef: sqref },
        );
    }
    return {
        sqref,
        pivot: pivot ?? false,
        ranges: ranges.map((r) => new FRange(host, r.startRow, r.startCol, r.endRow, r.endCol)),
    };
}

function commonFields(rule: CfRule | X14CfRule) {
    return {
        type: rule.type,
        stopIfTrue: rule.stopIfTrue ?? false,
        aboveAverage: rule.aboveAverage ?? true,
        percent: rule.percent ?? false,
        bottom: rule.bottom ?? false,
        equalAverage: rule.equalAverage ?? false,
        operator: rule.operator,
        text: rule.text,
        timePeriod: rule.timePeriod,
        rank: rule.rank,
        stdDev: rule.stdDev,
    };
}
