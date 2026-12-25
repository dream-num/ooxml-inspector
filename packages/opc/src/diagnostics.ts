/**
 * Part 级按 XSD 约束分类的跨格式非致命诊断码。
 * 用于桌面 Office 无修复弹窗打开的 XSD 违规写法，也记录以下关系异常。
 * 关系声明的 Id 或 Target 缺失或为空，以及 XLSX 页签的 r:id 显式为空字符串。
 * @public
 */
export type PartDiagnosticCode =
    | 'OUT_OF_ORDER_ELEMENT'
    | 'UNEXPECTED_ELEMENT'
    | 'CONFLICTING_ELEMENTS'
    | 'MISSING_REQUIRED_ATTRIBUTE'
    | 'INVALID_VALUE';

/**
 * 单条 Part 级非致命诊断记录，由所属 Part 的 `diagnostics` 提供。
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
