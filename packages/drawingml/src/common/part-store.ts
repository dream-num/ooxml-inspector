import type { Part } from '@ooxml-inspector/opc';

import { type PartDiagnostic, collectPartDiagnostics } from './diagnostics.js';

/** 具备 OPC 路径与非致命诊断列表的 XML Part 最小结构。 */
export interface DiagnosticPart {
    readonly path: string;
    readonly diagnostics: readonly PartDiagnostic[];
}

/**
 * 跨格式复用的 Part 按需加载与缓存容器。
 * 按 `(parse, part.path)` 复用已解析实例，并按 `part.path` 统一登记已加载 Part，
 * 使 Facade 层的横切能力（如 `diagnostics()` 聚合与未来扩展钩子）集中在单一入口维护。
 */
export class PartStore {
    private readonly byParser = new Map<unknown, Map<string, unknown>>();
    private readonly loaded = new Map<string, DiagnosticPart>();

    /** 登记外部已解析的根 Part（如 `WorkbookPart` / `PresentationPart`）。 */
    register<T extends DiagnosticPart>(model: T): T {
        this.loaded.set(model.path, model);
        return model;
    }

    /** 按 `(parse, part.path)` 复用或流式解析单个 XML Part 并自动登记。 */
    load<T extends DiagnosticPart>(part: Part, parse: (part: Part) => T): T {
        return this.loadWith(part, parse, (model) => model);
    }

    /** 按 `(parse, part.path)` 复用或解析带附加元数据的结果（如 `{ slide, strict }`），并登记内嵌 Part。 */
    loadWith<T>(part: Part, parse: (part: Part) => T, selectPart: (value: T) => DiagnosticPart): T {
        let cache = this.byParser.get(parse);
        if (cache === undefined) {
            cache = new Map();
            this.byParser.set(parse, cache);
        }
        const hit = cache.get(part.path) as T | undefined;
        if (hit !== undefined) return hit;
        const value = parse(part);
        cache.set(part.path, value);
        const model = selectPart(value);
        this.loaded.set(model.path, model);
        return value;
    }

    /** 检查指定路径上由对应解析器缓存的实例是否与目标一致（用于跨 Part 归属校验）。 */
    hasCached<T>(parse: (part: Part) => T, path: string, instance: T): boolean {
        return this.byParser.get(parse)?.get(path) === instance;
    }

    /** 只读聚合截至当前已加载并缓存的全部 Part 诊断（不触发未访问 Part 解析）。 */
    diagnostics(): readonly PartDiagnostic[] {
        return collectPartDiagnostics(this.loaded.values());
    }
}
