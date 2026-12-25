import type { XmlReader } from '@ooxml-inspector/xml';
import { X15, getRelTagAttr } from '../../common/namespace.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtensionChild } from '../shared/ext-lst.js';

/** 工作簿的 x15 透视表引用，按声明顺序保留关系 ID 原文及重复项。 @public */
export interface X15PivotTableReferencesExtension {
    readonly type: 'pivotTableReferences';
    readonly uri: string;
    readonly pivotTableReferences: readonly { readonly rId: string }[];
}

export function readPivotTableReferencesExtension(
    r: XmlReader,
    path: string,
    uri: string | undefined,
): X15PivotTableReferencesExtension | undefined {
    if (uri?.toUpperCase() !== '{983426D0-5260-488C-9760-48F4B6AC55F4}') return;
    const pivotTableReferences = readExtensionChild(
        r,
        X15,
        'pivotTableReferences',
        path,
        () => readReferences(r, path),
        'INVALID_WORKBOOK',
    );
    return { type: 'pivotTableReferences', uri, pivotTableReferences };
}

function readReferences(r: XmlReader, path: string) {
    const refs: { rId: string }[] = [];
    function invalid(reason: string) {
        return new XlsxError('INVALID_WORKBOOK', `${reason} in ${path}`, { path });
    }
    r.readChildren((child) => {
        if (child.namespace !== X15 || child.name !== 'pivotTableReference')
            throw invalid('Expected <x15:pivotTableReference> in <x15:pivotTableReferences>');
        const rId = getRelTagAttr(child, 'id');
        if (rId === undefined || !trimXmlWs(rId))
            throw invalid('Missing or empty r:id on <x15:pivotTableReference>');
        if (r.readSimpleText() !== '')
            throw invalid('Unexpected content in <x15:pivotTableReference>');
        refs.push({ rId });
    });
    if (!refs.length) throw invalid('Missing <x15:pivotTableReference>');
    return refs;
}
