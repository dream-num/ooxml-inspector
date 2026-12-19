import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    DRAWINGML_CHART_NS,
    DRAWINGML_MAIN_NS,
    EMPTY_DIAGNOSTICS,
    collectPartDiagnostics,
    finalizeDiagnostics,
    parseChartPart,
    parseThemePart,
} from '../src/index.js';
import type { PartDiagnostic } from '../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function makePart(path: string, xml: string) {
    const pkg = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            [path.replace(/^\//, '')]: strToU8(xml),
        }),
    );
    const part = pkg.part(path);
    if (!part) throw new Error(`Missing test part ${path}`);
    return part;
}

describe('PartDiagnostic shared helpers and DrawingMlPartModel contract', () => {
    it('reuses frozen EMPTY_DIAGNOSTICS when empty and preserves non-empty lists', () => {
        expect(Object.isFrozen(EMPTY_DIAGNOSTICS)).toBe(true);
        expect(EMPTY_DIAGNOSTICS).toEqual([]);
        expect(finalizeDiagnostics([])).toBe(EMPTY_DIAGNOSTICS);

        const list: PartDiagnostic[] = [
            {
                code: 'OUT_OF_ORDER_ELEMENT',
                path: '/xl/charts/chart1.xml',
                message: 'Out-of-order <c:dLblPos>',
            },
        ];
        expect(finalizeDiagnostics(list)).toBe(list);
        expect(collectPartDiagnostics([{ diagnostics: EMPTY_DIAGNOSTICS }])).toBe(
            EMPTY_DIAGNOSTICS,
        );
        const second: PartDiagnostic = {
            code: 'SHORT_HEX_RGB',
            path: '/xl/styles.xml',
            message: '6-digit rgb on <color>',
            rawValue: '000000',
        };
        expect(
            collectPartDiagnostics([
                { diagnostics: EMPTY_DIAGNOSTICS },
                { diagnostics: list },
                { diagnostics: [second] },
            ]),
        ).toEqual([...list, second]);
    });

    it('exposes empty diagnostics on valid DrawingML Parts', () => {
        const themePart = parseThemePart(
            makePart(
                '/xl/theme/theme1.xml',
                `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}" name="Office">
                    <a:themeElements>
                        <a:clrScheme name="Office">
                            <a:dk1><a:srgbClr val="000000"/></a:dk1>
                            <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                            <a:dk2><a:srgbClr val="111111"/></a:dk2>
                            <a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>
                            <a:accent1><a:srgbClr val="112233"/></a:accent1>
                            <a:accent2><a:srgbClr val="223344"/></a:accent2>
                            <a:accent3><a:srgbClr val="334455"/></a:accent3>
                            <a:accent4><a:srgbClr val="445566"/></a:accent4>
                            <a:accent5><a:srgbClr val="556677"/></a:accent5>
                            <a:accent6><a:srgbClr val="667788"/></a:accent6>
                            <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
                            <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
                        </a:clrScheme>
                        <a:fontScheme name="Office">
                            <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
                            <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
                        </a:fontScheme>
                        <a:fmtScheme name="Office">
                            <a:fillStyleLst><a:noFill/><a:noFill/><a:noFill/></a:fillStyleLst>
                            <a:lnStyleLst><a:ln/><a:ln/><a:ln/></a:lnStyleLst>
                            <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
                            <a:bgFillStyleLst><a:noFill/><a:noFill/><a:noFill/></a:bgFillStyleLst>
                        </a:fmtScheme>
                    </a:themeElements>
                </a:theme>`,
            ),
        );
        expect(themePart.diagnostics).toBe(EMPTY_DIAGNOSTICS);

        const chartPart = parseChartPart(
            makePart(
                '/xl/charts/chart1.xml',
                `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
            ),
        );
        expect(chartPart.diagnostics).toBe(EMPTY_DIAGNOSTICS);
    });
});
