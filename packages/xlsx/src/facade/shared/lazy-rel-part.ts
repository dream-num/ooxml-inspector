import type { DiagnosticPart, PartStore } from '@ooxml-inspector/drawingml';
import type { Part, Relationship } from '@ooxml-inspector/opc';

import { XlsxError } from '../../errors.js';
import type { XlsxErrorCode } from '../../errors.js';

/** 支持出向关系查找与目标解析的 OPC 宿主（`Package` 或 `Part`）。 */
export interface RelSource {
    readonly path?: string;
    relationships(): readonly Relationship[];
    resolveRel(id: string): Part | undefined;
    resolveRelTarget(id: string): string | undefined;
}

type LazySingleRelPartErrorConfig =
    | {
          /** 默认构造 `XlsxError` 时使用的错误码。 */
          readonly errorCode: XlsxErrorCode;
          readonly createError?: undefined;
      }
    | {
          readonly errorCode?: undefined;
          /** 自定义错误构造器（如 `theme` 需抛出 `DrawingMlError`）。 */
          readonly createError: (message: string, path: string | undefined) => Error;
      };

/** 单关系可选 Part 懒加载器的配置项。 */
export type LazySingleRelPartOptions<T> = {
    /** 关系所属宿主（如 `wb.rawPart`、`wb.rawPackage` 或 `ws.rawPart`）。 */
    readonly source: RelSource;
    /** 报错文案中的宿主名称（如 `'Workbook'`、`'Package'` 或 `'Worksheet /xl/worksheets/sheet1.xml'`）。 */
    readonly ownerLabel: string;
    /** 报错文案中的关系名称（如 `'styles'`、`'comments'`）。 */
    readonly relLabel: string;
    /** 匹配目标关系的谓词。 */
    readonly match: (rel: Relationship) => boolean;
    /** 目标 Part 流式解析器。 */
    readonly parse: (part: Part) => T;
    /** 可选：提供共享 PartStore 时统一走缓存与诊断登记。 */
    readonly store?: PartStore;
} & LazySingleRelPartErrorConfig;

/**
 * 构造单关系可选 Part 的按需懒加载函数：
 * - 无匹配关系：缓存并返回 `undefined`；
 * - 存在多条匹配关系或目标 Part 缺失：抛出类型化错误（失败不缓存）；
 * - 解析成功：缓存并返回结果，后续调用返回同一实例。
 */
export function createLazySingleRelPart<T>(
    options: LazySingleRelPartOptions<T>,
): () => T | undefined {
    let loaded = false;
    let cached: T | undefined;

    const buildError = (message: string, path: string | undefined): Error => {
        if (options.createError !== undefined) {
            return options.createError(message, path);
        }
        return new XlsxError(options.errorCode, message, path !== undefined ? { path } : undefined);
    };

    return () => {
        if (loaded) {
            return cached;
        }
        const rels = options.source.relationships().filter(options.match);
        const [rel] = rels;
        if (rel === undefined) {
            loaded = true;
            return undefined;
        }
        if (rels.length > 1) {
            throw buildError(
                `${options.ownerLabel} contains multiple (${rels.length}) ${options.relLabel} relationships`,
                options.source.path,
            );
        }
        const target = options.source.resolveRel(rel.id);
        if (target === undefined) {
            const targetPath = options.source.resolveRelTarget(rel.id);
            throw buildError(
                `Target part for ${options.relLabel} relationship ${JSON.stringify(rel.id)} (${targetPath ?? rel.target}) is missing`,
                targetPath ?? options.source.path,
            );
        }
        const parsed =
            options.store !== undefined
                ? options.store.load(target, options.parse as (part: Part) => T & DiagnosticPart)
                : options.parse(target);
        cached = parsed;
        loaded = true;
        return parsed;
    };
}
