import { PartParseContext } from '../common/diagnostics.js';

/**
 * 传统图表 Part（`<c:chartSpace>`）内部共享的解析上下文，
 * 收拢命名空间、变体标记、路径与非致命诊断收集，避免在子树读取器间层层透传位置参数。
 */
export class ChartParseContext extends PartParseContext {
    constructor(
        readonly cNs: string,
        readonly dmlNs: string,
        readonly isStrict: boolean,
        path: string,
    ) {
        super(path);
    }
}
