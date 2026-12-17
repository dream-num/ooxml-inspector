import { parseSlicersPart } from '../../parts/slicers/index.js';
import type { WorksheetPart } from '../../parts/worksheet/index.js';
import { lazySlicerParts } from '../shared/slicer-parts.js';

export function createSlicerLoader(sheet: WorksheetPart) {
    return lazySlicerParts(
        sheet.rawPart,
        () => sheet.extLst.flatMap((ext) => (ext.type === 'slicerList' ? ext.slicers : [])),
        'slicer',
        'INVALID_SLICERS',
        parseSlicersPart,
    );
}
