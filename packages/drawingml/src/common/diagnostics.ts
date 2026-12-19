/**
 * Part 级非致命 OOXML 规范违背的诊断码。
 * 仅用于违反 XSD、但桌面 Office 可无修复弹窗打开而放行的第三方非标写法。
 * @public
 */
export type PartDiagnosticCode =
    | 'OUT_OF_ORDER_ELEMENT'
    | 'INVALID_ENUM_VALUE'
    | 'SHORT_HEX_RGB'
    | 'ABSOLUTE_CELL_REF'
    | 'CONFLICTING_ELEMENTS';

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
    /** 可选：触发诊断的原始属性值（如 `'wide'`、`'000000'`、`'$A$3:$I$9'`）。 */
    readonly rawValue?: string;
}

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
        result.push(...part.diagnostics);
    }
    return result ?? EMPTY_DIAGNOSTICS;
}
