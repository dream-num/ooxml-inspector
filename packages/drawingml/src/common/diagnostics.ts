/**
 * Part 级按 XSD 约束分类的跨格式非致命诊断码。
 * 仅用于违反 XSD、但桌面 Office 可无修复弹窗打开而放行的第三方非标写法。
 * @public
 */
export type PartDiagnosticCode =
    | 'OUT_OF_ORDER_ELEMENT'
    | 'UNEXPECTED_ELEMENT'
    | 'CONFLICTING_ELEMENTS'
    | 'MISSING_REQUIRED_ATTRIBUTE'
    | 'INVALID_VALUE';

/**
 * 单条 Part 级非致命诊断记录，挂载于对应 `XmlPartModel.diagnostics`。
 * @public
 */
export interface PartDiagnostic {
    /** 稳定的机器可读诊断码，供程序化过滤或断言。 */
    readonly code: PartDiagnosticCode;
    /** 所属 OPC Part 的规范化路径（如 `'/xl/styles.xml'`）。 */
    readonly path: string;
    /** 人类可读的违规说明（含具体标签/属性名与上下文）。 */
    readonly message: string;
    /** XML 元素本地名（同 `XmlNode.name`，不含前缀）。CONFLICTING_ELEMENTS 指冲突元素的容器。 */
    readonly element?: string;
    /** XML 属性本地名（同 `XmlAttr.name`，不含前缀）。元素或元素文本违规时省略。 */
    readonly attribute?: string;
    /** 触发诊断的原始属性值或元素文本（如 `'wide'`、`'000000'`、`'$A$3:$I$9'`）。 */
    readonly rawValue?: string;
}

type PartDiagnosticDetail = Pick<PartDiagnostic, 'element' | 'attribute' | 'rawValue'>;

/** 共享冻结空诊断数组，无非标声明的 Part 复用以零分配返回。 */
export const EMPTY_DIAGNOSTICS: readonly PartDiagnostic[] = Object.freeze([]);

/** 将收集中的诊断列表收口为只读数组；为空时复用 {@link EMPTY_DIAGNOSTICS}。 */
export function finalizeDiagnostics(
    diagnostics: readonly PartDiagnostic[],
): readonly PartDiagnostic[] {
    return diagnostics.length === 0 ? EMPTY_DIAGNOSTICS : diagnostics;
}

/** 从已加载的 Part 集合只读聚合全部非致命诊断；全部为空时复用 {@link EMPTY_DIAGNOSTICS}。 */
export function collectPartDiagnostics(
    parts: Iterable<{ readonly diagnostics: readonly PartDiagnostic[] }>,
): readonly PartDiagnostic[] {
    let result: PartDiagnostic[] | undefined;
    for (const part of parts) {
        if (part.diagnostics.length === 0) continue;
        result ??= [];
        for (const diag of part.diagnostics) {
            result.push(diag);
        }
    }
    return result ?? EMPTY_DIAGNOSTICS;
}

/**
 * 单 Part 解析期共享的轻量上下文（按需懒分配诊断数组，无告警时零分配）。
 * 解析函数只需接收此上下文并调用 `warn()`，后续扩展解析期横切能力无需修改函数签名。
 */
export class PartParseContext {
    private list: PartDiagnostic[] | undefined;

    constructor(readonly path: string) {}

    /** 记录一条绑定当前 Part 路径的非致命规范违背诊断。 */
    warn(code: PartDiagnosticCode, message: string, detail?: PartDiagnosticDetail): void {
        const { element, attribute, rawValue } = detail ?? {};
        this.list ??= [];
        this.list.push({
            code,
            path: this.path,
            message,
            ...(element !== undefined && { element }),
            ...(attribute !== undefined && { attribute }),
            ...(rawValue !== undefined && { rawValue }),
        });
    }

    /** 收口为只读诊断数组；未记录任何诊断时复用 {@link EMPTY_DIAGNOSTICS}。 */
    diagnostics(): readonly PartDiagnostic[] {
        return this.list ?? EMPTY_DIAGNOSTICS;
    }
}
