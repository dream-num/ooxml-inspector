import type { DrawingAnchor, DrawingAnchorEntry } from '../src/index.js';

export function directAnchor(entry: DrawingAnchorEntry | undefined): DrawingAnchor {
    if (!entry || entry.type === 'alternateContent') throw new Error('样张缺少预期的直接锚点');
    return entry;
}
