import type { XmlReader } from '@ooxml-inspector/xml';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_STRICT_NS,
    isSpreadsheetNs,
} from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { XlsxError } from '../../errors.js';
import { MC_NS } from '../shared/mce.js';

/** 工作表自定义属性（ECMA-376 Part 1 §18.3.1.22）。值存放在 r:id 指向的独立部件。 @public */
export interface WorksheetCustomProperty {
    readonly name: string;
    readonly rId: string;
}

export function readCustomProperties(
    r: XmlReader,
    ns: string | undefined,
    path: string,
): readonly WorksheetCustomProperty[] {
    const invalid = (reason: string) =>
        new XlsxError('INVALID_WORKSHEET', `${reason} in ${path}`, { path });
    const strict = ns === SPREADSHEET_STRICT_NS;
    const entries: WorksheetCustomProperty[] = [];
    let hasAlternate = false;
    r.readChildren((child) => {
        if (child.namespace === MC_NS && child.name === 'AlternateContent') hasAlternate = true;
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.namespace !== ns || child.name !== 'customPr')
            throw invalid(`Unexpected <${child.name}> in <customProperties>`);
        const raw = child.attr('name');
        const rId = child.attr('id', strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS);
        if (raw === undefined || rId === undefined)
            throw invalid('Missing name or r:id on <customPr>');
        if (child.attr('id', strict ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS) !== undefined)
            throw invalid('Mixed relationship namespaces on <customPr>');
        if (r.readSimpleText() !== '') throw invalid('Expected empty <customPr>');
        entries.push({ name: decodeXstring(raw), rId });
    });
    if (!entries.length && !hasAlternate) throw invalid('Missing <customPr> in <customProperties>');
    return entries;
}
