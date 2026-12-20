import type { DiagnosticPart, PartStore } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { XlsxError } from '../../errors.js';

// [MS-XLSX] §2.1.7–8 列出 2010 URI，公开工作簿使用 2011 URI。
const types = {
    timelineCache: [
        'http://schemas.microsoft.com/office/2010/relationships/TimelineCache',
        'http://schemas.microsoft.com/office/2011/relationships/timelineCache',
    ],
    timeline: [
        'http://schemas.microsoft.com/office/2010/relationships/Timeline',
        'http://schemas.microsoft.com/office/2011/relationships/timeline',
    ],
};

export function lazyTimelineParts<T extends DiagnosticPart>(
    source: Part,
    kind: keyof typeof types,
    refs: () => readonly { readonly rId: string }[],
    store: PartStore,
    parse: (part: Part) => T,
) {
    const code = kind === 'timeline' ? 'INVALID_TIMELINES' : 'INVALID_TIMELINE_CACHE';
    let cached: readonly T[] | undefined;
    return () => {
        if (cached) return cached;
        cached = refs().map(({ rId }) => {
            const rel = source.relationship(rId);
            if (!rel || rel.targetMode === 'External' || !types[kind].includes(rel.type))
                throw new XlsxError(
                    code,
                    `Expected internal ${kind} relationship ${JSON.stringify(rId)} in ${source.path}`,
                    { path: source.path },
                );
            const target = source.resolveRel(rId);
            if (!target)
                throw new XlsxError(
                    code,
                    `Missing ${kind} target for ${JSON.stringify(rId)} in ${source.path}`,
                    { path: source.resolveRelTarget(rId) ?? source.path },
                );
            return store.load(target, parse);
        });
        return cached;
    };
}
