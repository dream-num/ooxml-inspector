import type { DiagnosticPart, PartStore } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { isOfficeRelType } from '../../common/namespace.js';
import { XlsxError, type XlsxErrorCode } from '../../errors.js';
import { parseMetadataPart } from '../../parts/metadata/index.js';
import {
    parseRichValueDataPart,
    parseRichValueRelsPart,
    parseRichValueStructurePart,
    parseRichValueTypesPart,
} from '../../parts/rich-values/index.js';
import { createLazySingleRelPart } from '../shared/lazy-rel-part.js';

const base = 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue';
const imageRel = 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel';

type Target = () => Part | undefined;

// 区分悬空关系与单个 Part 的声明错误，供富值门面在解引用时报告。
class RichValueRelationshipError extends XlsxError {}

// 关系缺失与已声明但无法定位目标均为解引用错误。单 Part 解析错误原样透出。
export function requireRichValuePart<T>(load: () => T | undefined, label: string, path: string): T {
    let part: T | undefined;
    try {
        part = load();
    } catch (cause) {
        if (!(cause instanceof RichValueRelationshipError)) throw cause;
        throw new XlsxError('INVALID_RICH_VALUE', cause.message, {
            path: cause.path ?? path,
            cause,
        });
    }
    if (!part) {
        throw new XlsxError('INVALID_RICH_VALUE', `Missing ${label} part`, { path });
    }
    return part;
}

// 只沿 OPC 关系定位，不解析路径上其他部件的正文。
function findTarget(source: Part, type: string, errorCode: XlsxErrorCode) {
    return createLazySingleRelPart({
        source,
        ownerLabel: source.path,
        relLabel: type,
        match: (rel) => rel.type === type,
        parse: (part) => part,
        createError: (message, path) =>
            new RichValueRelationshipError(errorCode, message, { path: path ?? source.path }),
    });
}

export function metadataAndRichValueParts(workbook: Part, store: PartStore) {
    const metadata = createLazySingleRelPart({
        source: workbook,
        ownerLabel: 'Workbook',
        relLabel: 'sheetMetadata',
        match: (rel) => isOfficeRelType(rel.type, 'sheetMetadata'),
        parse: (part) => part,
        errorCode: 'INVALID_METADATA',
    });
    // Excel 直接从工作簿引用，MS-XLSX 还规定了逐级引用。同一目标只读一次。
    function target(parent: Target, type: string, code: XlsxErrorCode): Target {
        const direct = findTarget(workbook, type, code);
        let loaded = false;
        let cached: Part | undefined;
        return () => {
            if (loaded) return cached;
            const first = direct();
            const source = parent();
            const nested = source && findTarget(source, type, code)();
            if (first && nested && first.path !== nested.path)
                throw new RichValueRelationshipError(
                    code,
                    `Conflicting targets for ${type}: ${first.path} and ${nested.path}`,
                    { path: workbook.path },
                );
            cached = first ?? nested;
            loaded = true;
            return cached;
        };
    }
    function load<T extends DiagnosticPart>(get: Target, parse: (part: Part) => T) {
        return () => {
            const part = get();
            return part && store.load(part, parse);
        };
    }
    const data = target(metadata, base, 'INVALID_RICH_VALUE_DATA');
    const structures = target(data, `${base}Structure`, 'INVALID_RICH_VALUE_STRUCTURE');
    const types = target(structures, `${base}Types`, 'INVALID_RICH_VALUE_TYPES');
    const rels = target(data, imageRel, 'INVALID_RICH_VALUE_RELS');
    return {
        metadata: load(metadata, parseMetadataPart),
        richValueData: load(data, parseRichValueDataPart),
        richValueStructure: load(structures, parseRichValueStructurePart),
        richValueTypes: load(types, parseRichValueTypesPart),
        richValueRels: load(rels, parseRichValueRelsPart),
    };
}
