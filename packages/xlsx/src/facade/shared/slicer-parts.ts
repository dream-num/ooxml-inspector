import type { DiagnosticPart, PartStore } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { XlsxError } from '../../errors.js';

/** 按扩展内的声明顺序加载，重复的目标复用同一 Part。 */
export function lazySlicerCaches<T extends DiagnosticPart>(
    source: Part,
    refs: () => readonly { readonly rId: string }[],
    store: PartStore,
    parse: (part: Part) => T,
) {
    let result: readonly T[] | undefined;
    return () => {
        if (result) return result;
        result = refs().map(({ rId }) => {
            const rel = source.relationship(rId);
            if (
                rel?.type !==
                    'http://schemas.microsoft.com/office/2007/relationships/slicerCache' ||
                rel.targetMode === 'External'
            ) {
                throw new XlsxError(
                    'INVALID_SLICER_CACHE',
                    `Expected internal slicerCache relationship ${JSON.stringify(rId)} in ${source.path}`,
                    { path: source.path },
                );
            }
            const target = source.resolveRel(rId);
            if (!target)
                throw new XlsxError(
                    'INVALID_SLICER_CACHE',
                    `Missing slicerCache target for ${JSON.stringify(rId)} in ${source.path}`,
                    { path: source.resolveRelTarget(rId) ?? source.path },
                );
            return store.load(target, parse);
        });
        return result;
    };
}
