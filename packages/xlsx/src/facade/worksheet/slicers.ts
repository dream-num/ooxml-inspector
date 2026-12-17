import { XlsxError } from '../../errors.js';
import { type SlicersPart, parseSlicersPart } from '../../parts/slicers/index.js';
import type { WorksheetPart } from '../../parts/worksheet/index.js';

const SLICER_REL = 'http://schemas.microsoft.com/office/2007/relationships/slicer';

/** 按声明顺序取视图 Part，保留重复引用，整批成功后再缓存。 */
export function createSlicerLoader(sheet: WorksheetPart) {
    let result: readonly SlicersPart[] | undefined;
    return () => {
        if (result) return result;
        const source = sheet.rawPart;
        const parts = new Map<string, SlicersPart>();
        const refs = sheet.extLst.flatMap((ext) => (ext.type === 'slicerList' ? ext.slicers : []));
        result = refs.map(({ rId }) => {
            const rel = source.relationship(rId);
            if (rel?.type !== SLICER_REL || rel.targetMode === 'External') {
                throw new XlsxError(
                    'INVALID_SLICERS',
                    `Expected internal slicer relationship ${JSON.stringify(rId)} in ${source.path}`,
                    { path: source.path },
                );
            }
            const target = source.resolveRel(rId);
            if (!target)
                throw new XlsxError(
                    'INVALID_SLICERS',
                    `Missing slicer target for ${JSON.stringify(rId)} in ${source.path}`,
                    { path: source.resolveRelTarget(rId) ?? source.path },
                );
            const cached = parts.get(target.path);
            if (cached) return cached;
            const part = parseSlicersPart(target);
            parts.set(target.path, part);
            return part;
        });
        return result;
    };
}
