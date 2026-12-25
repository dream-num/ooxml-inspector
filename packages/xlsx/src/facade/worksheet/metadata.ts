import { XlsxError } from '../../errors.js';
import type { FutureMetadataBlock, MetadataPart } from '../../parts/metadata/index.js';

/** cm 与 vm 均从 1 开始。检查块中所有记录的类型，仅解引用所查类型的零基 v。 */
export function futureMetadataBlocks(
    meta: MetadataPart | undefined,
    kind: 'cm' | 'vm',
    index: number,
    cellRef: string,
    sheetPath: string,
): readonly FutureMetadataBlock[] {
    if (!meta) {
        throw new XlsxError(
            'INVALID_METADATA',
            `Cell ${cellRef} declares ${kind}=${index} but workbook has no metadata part`,
            { path: sheetPath, cellRef },
        );
    }
    const blocks = kind === 'cm' ? meta.cellMetadata : meta.valueMetadata;
    const name = kind === 'cm' ? 'XLDAPR' : 'XLRICHVALUE';
    const block = blocks[index - 1];
    if (!block) {
        throw new XlsxError(
            'INVALID_METADATA',
            `Metadata index ${kind}=${index} out of bounds (size=${blocks.length}) at ${cellRef}`,
            { path: meta.path, cellRef },
        );
    }

    const matches: FutureMetadataBlock[] = [];
    for (const rc of block.rc) {
        const type = meta.metadataTypes[rc.t - 1];
        if (!type) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Metadata type index t=${rc.t} out of bounds (size=${meta.metadataTypes.length}) at ${cellRef}`,
                { path: meta.path, cellRef },
            );
        }
        if (type.name !== name) continue;
        const future = meta.futureMetadata.find((entry) => entry.name === name);
        const target = future?.bk[rc.v];
        if (!target) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Future metadata index v=${rc.v} out of bounds for ${name} at ${cellRef}`,
                { path: meta.path, cellRef },
            );
        }
        matches.push(target);
    }
    return matches;
}
