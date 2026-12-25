import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { parseChartsheetPart } from '../../../src/parts/chartsheet/index.js';
import { parseWorksheetPart } from '../../../src/parts/worksheet/index.js';

const slots = 'lho lhe lhf cho che chf rho rhe rhf lfo lfe lff cfo cfe cff rfo rfe rff'.split(' ');
const ref = '<drawingHF r:id="a"/>';
describe.each(['worksheet', 'chartsheet'])('%s 页眉页脚绘图声明', (host) => {
    const ws = host === 'worksheet';
    const error = expect.objectContaining({
        code: ws ? 'INVALID_WORKSHEET' : 'INVALID_CHARTSHEET',
    });
    function read(body: string, strict = false) {
        const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
        const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
        const base = ws
            ? '<sheetData/>'
            : '<sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="main"/>';
        const pkg = openPackage(
            zipSync({
                '[Content_Types].xml': strToU8(
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
                ),
                's.xml': strToU8(
                    `<${host} xmlns="${ns}" xmlns:r="${rel}">${base}${body}</${host}>`,
                ),
            }),
        );
        const p = pkg.part('/s.xml');
        if (!p) throw new Error('missing sheet');
        return ws ? parseWorksheetPart(p) : parseChartsheetPart(p);
    }
    it.each([false, true])('区分 18 个位置、零、上界与省略，Strict=%s', (strict) => {
        const values = slots.map((key, i) => [key, i] as const);
        const attrs = values.map(([key, i]) => `${key}=" +00${i} "`).join(' ');
        expect(
            read(`<drawingHF r:id="h" ${attrs}/><picture r:id="p"/>`, strict).drawingHF,
        ).toStrictEqual({ rId: 'h', ...Object.fromEntries(values) });
        const d = read('<drawingHF r:id="" lho="-00" rff="4294967295"/>', strict).drawingHF;
        expect(d).toMatchObject({ rId: '', lho: 0, rff: 4294967295 });
        expect(d?.che).toBeUndefined();
        expect(read('', strict).drawingHF).toBeUndefined();
    });
    it.each([false, true])('拒绝重复、乱序、混用关系、非法属性与非空内容，Strict=%s', (strict) => {
        const other = strict ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS;
        for (const bad of [
            '<drawingHF/>',
            ref + ref,
            `<picture r:id="p"/>${ref}`,
            `<drawingHF xmlns:r="${other}" r:id="x"/>`,
            `<drawingHF xmlns:s="${other}" r:id="x" s:id="y"/>`,
            '<drawingHF r:id="x"><picture/></drawingHF>',
            '<drawingHF r:id="x">1</drawingHF>',
            '<drawingHF r:id="x"> </drawingHF>',
            `<drawingHF xmlns="${strict ? SPREADSHEET_NS : SPREADSHEET_STRICT_NS}" xmlns:r="${other}" r:id="x"/>`,
            ...['-1', '1.2', '4294967296', 'x', '', '&#160;2'].map(
                (raw) => `<drawingHF r:id="h" che="${raw}"/>`,
            ),
        ])
            expect(() => read(bad, strict), bad).toThrowError(error);
    });
    it('VML 仅用于 Transitional，替代分支不选边', () => {
        const legacy = '<legacyDrawingHF r:id="v"/>';
        expect(read(legacy + ref).legacyDrawingHF).toEqual({ rId: 'v' });
        expect(() => read(ref + legacy)).toThrowError(error);
        expect(() => read(legacy, true)).toThrowError(error);
        const alt = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:h="urn:h"><mc:Choice Requires="h">${ref}</mc:Choice><mc:Fallback>${legacy}</mc:Fallback></mc:AlternateContent>`;
        const p = read(alt);
        expect(p.drawingHF).toBeUndefined();
        expect(p.legacyDrawingHF).toBeUndefined();
        expect(p.xmlDocument().root.rawStr()).toContain(alt);
    });
});
