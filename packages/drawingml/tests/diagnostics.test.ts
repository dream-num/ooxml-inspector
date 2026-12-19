import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    DRAWINGML_CHART_NS,
    DRAWINGML_MAIN_NS,
    EMPTY_DIAGNOSTICS,
    PartParseContext,
    PartStore,
    collectPartDiagnostics,
    finalizeDiagnostics,
    parseChartPart,
    parseThemePart,
} from '../src/index.js';
import type { DiagnosticPart, PartDiagnostic } from '../src/index.js';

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
            code: 'INVALID_VALUE',
            element: 'color',
            attribute: 'rgb',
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

        // Guard against V8 call-stack overflow when aggregating large diagnostic arrays
        const huge: PartDiagnostic[] = Array.from({ length: 200_000 }, (_, i) => ({
            code: 'INVALID_VALUE',
            element: 'autoFilter',
            attribute: 'ref',
            path: '/xl/worksheets/sheet1.xml',
            message: `diag ${i}`,
        }));
        const collectedHuge = collectPartDiagnostics([{ diagnostics: huge }]);
        expect(collectedHuge.length).toBe(200_000);
        expect(collectedHuge[0]).toEqual(huge[0]);
        expect(collectedHuge[199_999]).toEqual(huge[199_999]);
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

    it('PartParseContext lazily allocates diagnostics and binds them to path', () => {
        const clean = new PartParseContext('/xl/styles.xml');
        expect(clean.path).toBe('/xl/styles.xml');
        expect(clean.diagnostics()).toBe(EMPTY_DIAGNOSTICS);

        const ctx = new PartParseContext('/ppt/presentation.xml');
        ctx.warn('OUT_OF_ORDER_ELEMENT', '<p:notesMasterIdLst> after <p:sldIdLst>');
        ctx.warn('INVALID_VALUE', 'Unknown sldSz/@type', {
            element: 'sldSz',
            attribute: 'type',
            rawValue: 'wide',
        });

        expect(ctx.diagnostics()).toStrictEqual([
            {
                code: 'OUT_OF_ORDER_ELEMENT',
                path: '/ppt/presentation.xml',
                message: '<p:notesMasterIdLst> after <p:sldIdLst>',
            },
            {
                code: 'INVALID_VALUE',
                element: 'sldSz',
                attribute: 'type',
                path: '/ppt/presentation.xml',
                message: 'Unknown sldSz/@type',
                rawValue: 'wide',
            },
        ]);
    });

    it('元素级诊断省略属性和原值，元素文本诊断保留空字符串', () => {
        const ctx = new PartParseContext('/part.xml');
        ctx.warn('UNEXPECTED_ELEMENT', 'Unexpected child', { element: 'child' });
        ctx.warn('INVALID_VALUE', 'Empty text', { element: 'label', rawValue: '' });
        expect(ctx.diagnostics()).toStrictEqual([
            {
                code: 'UNEXPECTED_ELEMENT',
                path: ctx.path,
                message: 'Unexpected child',
                element: 'child',
            },
            {
                code: 'INVALID_VALUE',
                path: ctx.path,
                message: 'Empty text',
                element: 'label',
                rawValue: '',
            },
        ]);
    });

    it('PartStore caches by (parse, path), supports loadWith/hasCached, and aggregates diagnostics', () => {
        const store = new PartStore();
        expect(store.diagnostics()).toBe(EMPTY_DIAGNOSTICS);

        const rootDiag: PartDiagnostic = {
            code: 'INVALID_VALUE',
            element: 'sldSz',
            attribute: 'type',
            path: '/ppt/presentation.xml',
            message: 'Unknown sldSz/@type',
            rawValue: 'wide',
        };
        const rootModel: DiagnosticPart = {
            path: '/ppt/presentation.xml',
            diagnostics: [rootDiag],
        };
        expect(store.register(rootModel)).toBe(rootModel);

        const partA = makePart('/xl/styles.xml', '<styleSheet/>');
        const partB = makePart('/xl/drawings/drawing1.xml', '<wsDr/>');

        let parseACalls = 0;
        const diagA: PartDiagnostic = {
            code: 'INVALID_VALUE',
            element: 'color',
            attribute: 'rgb',
            path: partA.path,
            message: '6-digit rgb',
            rawValue: '000000',
        };
        const parseA = (part: typeof partA): DiagnosticPart => {
            parseACalls += 1;
            return { path: part.path, diagnostics: [diagA] };
        };

        const firstA = store.load(partA, parseA);
        const secondA = store.load(partA, parseA);
        expect(secondA).toBe(firstA);
        expect(parseACalls).toBe(1);
        expect(store.hasCached(parseA, partA.path, firstA)).toBe(true);
        expect(store.hasCached(parseA, partA.path, { path: partA.path, diagnostics: [] })).toBe(
            false,
        );

        let altCalls = 0;
        const parseAAlt = (part: typeof partA): DiagnosticPart => {
            altCalls += 1;
            return { path: part.path, diagnostics: [diagA] };
        };
        const altA = store.load(partA, parseAAlt);
        expect(altA).not.toBe(firstA);
        expect(altCalls).toBe(1);
        expect(store.hasCached(parseA, partA.path, altA)).toBe(false);
        expect(store.hasCached(parseAAlt, partA.path, altA)).toBe(true);

        let parseBCalls = 0;
        const diagB: PartDiagnostic = {
            code: 'OUT_OF_ORDER_ELEMENT',
            path: partB.path,
            message: 'Out-of-order element',
        };
        const parseB = (part: typeof partB) => {
            parseBCalls += 1;
            return {
                drawing: { path: part.path, diagnostics: [diagB] },
                strict: false,
            };
        };
        const firstB = store.loadWith(partB, parseB, (entry) => entry.drawing);
        const secondB = store.loadWith(partB, parseB, (entry) => entry.drawing);
        expect(secondB).toBe(firstB);
        expect(parseBCalls).toBe(1);

        expect(store.diagnostics()).toEqual([rootDiag, diagA, diagB]);
    });
});
