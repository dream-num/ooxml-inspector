import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
    drawingTextBodyToPlainText,
    parseDrawingCoordinate,
    parsePositiveCoordinate,
    readDrawingBlipFill,
    readDrawingShapeProperties,
    readDrawingTextBody,
} from '../src/index.js';

describe('drawingml/main shared readers (spPr, blipFill, txBody)', () => {
    it('reads shapeProperties (xfrm, prstGeom, gradFill, ln) and blipFill (Transitional & Strict)', () => {
        const spPr = readXml(
            `<a:spPr xmlns:a="${DRAWINGML_MAIN_NS}" bwMode="auto">
                <a:xfrm rot="5400000" flipH="1"><a:off x="100" y="200"/><a:ext cx="300" cy="400"/></a:xfrm>
                <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
                <a:gradFill flip="xy" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill>
                <a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln>
            </a:spPr>`,
            (r) =>
                readDrawingShapeProperties(
                    r,
                    r.readRoot(),
                    DRAWINGML_MAIN_NS,
                    'INVALID_DRAWING',
                    '/test.xml',
                ),
        );

        expect(spPr).toEqual({
            extLst: [],
            bwMode: 'auto',
            xfrm: {
                off: { x: 100, y: 200 },
                ext: { cx: 300, cy: 400 },
                rot: 5400000,
                flipH: true,
                flipV: undefined,
            },
            prstGeom: { prst: 'roundRect', avLst: [] },
            fill: {
                type: 'gradFill',
                flip: 'xy',
                rotWithShape: true,
                stops: [
                    { pos: 0, color: { type: 'srgbClr', val: 'FF0000', transforms: [] } },
                    { pos: 100000, color: { type: 'srgbClr', val: '0000FF', transforms: [] } },
                ],
            },
            ln: {
                extLst: [],
                w: 12700,
                cap: 'flat',
                cmpd: 'sng',
                algn: 'ctr',
                fill: {
                    type: 'solidFill',
                    color: { type: 'srgbClr', val: '000000', transforms: [] },
                },
                dash: { type: 'prstDash', val: 'dash' },
            },
        });

        const blipFill = readXml(
            `<a:blipFill xmlns:a="${DRAWINGML_MAIN_STRICT_NS}" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships" dpi="300" rotWithShape="0">
                <a:blip r:embed="rId2" cstate="print"/>
                <a:srcRect l="5%" t="10%"/>
                <a:stretch><a:fillRect/></a:stretch>
            </a:blipFill>`,
            (r) =>
                readDrawingBlipFill(
                    r,
                    r.readRoot(),
                    DRAWINGML_MAIN_STRICT_NS,
                    'INVALID_DRAWING',
                    '/test.xml',
                ),
        );
        expect(blipFill).toEqual({
            dpi: 300,
            rotWithShape: false,
            blip: { embed: 'rId2', link: undefined, cstate: 'print', effects: [], extLst: [] },
            srcRect: { l: 5000, t: 10000, r: undefined, b: undefined },
            stretch: { fillRect: { l: undefined, t: undefined, r: undefined, b: undefined } },
        });

        const emptyStretch = readXml(
            `<a:blipFill xmlns:a="${DRAWINGML_MAIN_NS}"><a:stretch/></a:blipFill>`,
            (r) =>
                readDrawingBlipFill(
                    r,
                    r.readRoot(),
                    DRAWINGML_MAIN_NS,
                    'INVALID_DRAWING',
                    '/test.xml',
                ),
        );
        expect(emptyStretch.stretch).toEqual({ fillRect: undefined });

        const emptySolid = readXml(
            `<a:spPr xmlns:a="${DRAWINGML_MAIN_NS}"><a:solidFill/></a:spPr>`,
            (r) =>
                readDrawingShapeProperties(
                    r,
                    r.readRoot(),
                    DRAWINGML_MAIN_NS,
                    'INVALID_DRAWING',
                    '/test.xml',
                ),
        );
        expect(emptySolid.fill).toEqual({ type: 'solidFill', color: undefined });
    });

    it('reads txBody paragraphs/runs/breaks/fields, extracts plain text, and fails fast on missing bodyPr/p', () => {
        const body = readXml(
            `<a:txBody xmlns:a="${DRAWINGML_MAIN_NS}">
                <a:bodyPr anchor="ctr" wrap="square"/>
                <a:lstStyle/>
                <a:p>
                    <a:pPr algn="ctr" lvl="0"/>
                    <a:r><a:rPr lang="en-US" sz="1200" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Line 1</a:t></a:r>
                    <a:br/>
                    <a:fld id="{11111111-1111-1111-1111-111111111111}" type="slidenum"><a:t>2</a:t></a:fld>
                </a:p>
                <a:p><a:r><a:t>Para 2</a:t></a:r></a:p>
            </a:txBody>`,
            (r) => {
                r.readRoot();
                return readDrawingTextBody(r, DRAWINGML_MAIN_NS, 'INVALID_DRAWING', '/test.xml');
            },
        );
        expect(body.bodyPr).toMatchObject({ anchor: 'ctr', wrap: 'square' });
        expect(drawingTextBodyToPlainText(body)).toBe('Line 1\n2\nPara 2');

        expect(() =>
            readXml(`<a:txBody xmlns:a="${DRAWINGML_MAIN_NS}"><a:bodyPr/></a:txBody>`, (r) => {
                r.readRoot();
                return readDrawingTextBody(r, DRAWINGML_MAIN_NS, 'INVALID_DRAWING', '/test.xml');
            }),
        ).toThrow(DrawingMlError);
    });

    it('rejects conflicting/duplicate children, malformed gsLst, invalid GUIDs, and out-of-range EMU bounds', () => {
        const parseSpPr = (xml: string) =>
            readXml(xml, (r) =>
                readDrawingShapeProperties(
                    r,
                    r.readRoot(),
                    DRAWINGML_MAIN_NS,
                    'INVALID_DRAWING',
                    '/test.xml',
                ),
            );
        const parseBlip = (xml: string) =>
            readXml(xml, (r) =>
                readDrawingBlipFill(
                    r,
                    r.readRoot(),
                    DRAWINGML_MAIN_NS,
                    'INVALID_DRAWING',
                    '/test.xml',
                ),
            );
        const parseTx = (xml: string) =>
            readXml(xml, (r) => {
                r.readRoot();
                return readDrawingTextBody(r, DRAWINGML_MAIN_NS, 'INVALID_DRAWING', '/test.xml');
            });

        // spPr sequence & choice conflicts
        expect(() =>
            parseSpPr(
                `<a:spPr xmlns:a="${DRAWINGML_MAIN_NS}"><a:noFill/><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:spPr>`,
            ),
        ).toThrow(DrawingMlError);
        expect(() =>
            parseSpPr(
                `<a:spPr xmlns:a="${DRAWINGML_MAIN_NS}"><a:prstGeom prst="rect"/><a:custGeom/></a:spPr>`,
            ),
        ).toThrow(DrawingMlError);
        expect(() =>
            parseSpPr(`<a:spPr xmlns:a="${DRAWINGML_MAIN_NS}"><a:ln/><a:xfrm/></a:spPr>`),
        ).toThrow(DrawingMlError);

        // gradFill gsLst cardinality & duplicates
        expect(() =>
            parseSpPr(
                `<a:spPr xmlns:a="${DRAWINGML_MAIN_NS}"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs></a:gsLst></a:gradFill></a:spPr>`,
            ),
        ).toThrow(DrawingMlError);
        expect(() =>
            parseSpPr(
                `<a:spPr xmlns:a="${DRAWINGML_MAIN_NS}"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill></a:spPr>`,
            ),
        ).toThrow(DrawingMlError);

        // blipFill sequence & conflicting fill modes
        expect(() =>
            parseBlip(
                `<a:blipFill xmlns:a="${DRAWINGML_MAIN_NS}"><a:tile/><a:stretch/></a:blipFill>`,
            ),
        ).toThrow(DrawingMlError);
        expect(() =>
            parseBlip(`<a:blipFill xmlns:a="${DRAWINGML_MAIN_NS}"><a:blip/><a:blip/></a:blipFill>`),
        ).toThrow(DrawingMlError);

        // txBody run cardinality/order and ST_Guid validation
        expect(() =>
            parseTx(
                `<a:txBody xmlns:a="${DRAWINGML_MAIN_NS}"><a:bodyPr/><a:p><a:r><a:t>a</a:t><a:t>b</a:t></a:r></a:p></a:txBody>`,
            ),
        ).toThrow(DrawingMlError);
        expect(() =>
            parseTx(
                `<a:txBody xmlns:a="${DRAWINGML_MAIN_NS}"><a:bodyPr/><a:p><a:r><a:t>a</a:t><a:rPr/></a:r></a:p></a:txBody>`,
            ),
        ).toThrow(DrawingMlError);
        expect(() =>
            parseTx(
                `<a:txBody xmlns:a="${DRAWINGML_MAIN_NS}"><a:bodyPr/><a:p><a:fld id="not-a-guid"><a:t>1</a:t></a:fld></a:p></a:txBody>`,
            ),
        ).toThrow(DrawingMlError);

        // ECMA-376 ST_CoordinateUnqualified / ST_PositiveCoordinate max = 27273042316900
        expect(parseDrawingCoordinate('27273042316900', 'x', 'INVALID_DRAWING', '/test.xml')).toBe(
            27273042316900,
        );
        expect(
            parsePositiveCoordinate('27273042316900', 'cx', 'INVALID_DRAWING', '/test.xml'),
        ).toBe(27273042316900);
        expect(() =>
            parseDrawingCoordinate('27273042316901', 'x', 'INVALID_DRAWING', '/test.xml'),
        ).toThrow(DrawingMlError);
        expect(() =>
            parsePositiveCoordinate('27273042316901', 'cx', 'INVALID_DRAWING', '/test.xml'),
        ).toThrow(DrawingMlError);
    });
});
