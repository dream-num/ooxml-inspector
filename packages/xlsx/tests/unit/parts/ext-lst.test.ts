import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseCalcChainPart } from '../../../src/parts/calc-chain/index.js';
import { parseChartsheetPart } from '../../../src/parts/chartsheet/index.js';
import { parseCommentsPart } from '../../../src/parts/comments/index.js';
import { parseExternalLinkPart } from '../../../src/parts/external-links/index.js';
import { parsePersonsPart } from '../../../src/parts/persons/index.js';
import { parseSharedStringsPart } from '../../../src/parts/shared-strings/index.js';
import { parseStylesPart } from '../../../src/parts/styles/index.js';
import { parseTablePart } from '../../../src/parts/table/index.js';
import { parseThreadedCommentsPart } from '../../../src/parts/threaded-comments/index.js';
import { parseWorkbookPart } from '../../../src/parts/workbook/index.js';
import { parseWorksheetPart } from '../../../src/parts/worksheet/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const TC_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const EXT_NS = 'urn:example:ext';

function makePart(path: string, xml: string) {
    const cleanPath = path.startsWith('/') ? path.slice(1) : path;
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        [cleanPath]: strToU8(xml),
    });
    const part = openPackage(archive).part(`/${cleanPath}`);
    if (part === undefined) {
        throw new Error(`missing part ${path}`);
    }
    return part;
}

const SAMPLE_EXT_LST = `<extLst>
    <ext uri="{AAAA-1111}"><ex:item k="v"/></ext>
    <ext><ex:noUri/></ext>
</extLst>`;

const SAMPLE_TC_EXT_LST = `<extLst>
    <x:ext uri="{AAAA-1111}"><ex:item k="v"/></x:ext>
    <x:ext><ex:noUri/></x:ext>
</extLst>`;

describe('parts/* (<extLst> unknown XmlNode preservation and validation)', () => {
    it('preserves <extLst> entries with inherited namespaces and optional uri across all SpreadsheetML and MS-XLSX parts', () => {
        const cases = [
            {
                label: 'WorkbookPart',
                extLst: parseWorkbookPart(
                    makePart(
                        '/xl/workbook.xml',
                        `<workbook xmlns="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}"><sheets/>${SAMPLE_EXT_LST}</workbook>`,
                    ),
                ).extLst,
            },
            {
                label: 'WorksheetPart',
                extLst: parseWorksheetPart(
                    makePart(
                        '/xl/worksheets/sheet1.xml',
                        `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}"><sheetData/>${SAMPLE_EXT_LST}</worksheet>`,
                    ),
                ).extLst,
            },
            {
                label: 'StylesPart',
                extLst: parseStylesPart(
                    makePart(
                        '/xl/styles.xml',
                        `<styleSheet xmlns="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}">${SAMPLE_EXT_LST}</styleSheet>`,
                    ),
                ).extLst,
            },
            {
                label: 'SharedStringsPart',
                extLst: parseSharedStringsPart(
                    makePart(
                        '/xl/sharedStrings.xml',
                        `<sst xmlns="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}"><si><t>A</t></si>${SAMPLE_EXT_LST}</sst>`,
                    ),
                ).extLst,
            },
            {
                label: 'CalcChainPart',
                extLst: parseCalcChainPart(
                    makePart(
                        '/xl/calcChain.xml',
                        `<calcChain xmlns="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}"><c r="A1" i="1"/>${SAMPLE_EXT_LST}</calcChain>`,
                    ),
                ).extLst,
            },
            {
                label: 'TablePart',
                extLst: parseTablePart(
                    makePart(
                        '/xl/tables/table1.xml',
                        `<table xmlns="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}" id="1" displayName="T1" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="Col1"/></tableColumns>${SAMPLE_EXT_LST}</table>`,
                    ),
                ).extLst,
            },
            {
                label: 'CommentsPart',
                extLst: parseCommentsPart(
                    makePart(
                        '/xl/comments1.xml',
                        `<comments xmlns="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}"><authors><author>A</author></authors><commentList/>${SAMPLE_EXT_LST}</comments>`,
                    ),
                ).extLst,
            },
            {
                label: 'ChartsheetPart',
                extLst: parseChartsheetPart(
                    makePart(
                        '/xl/chartsheets/sheet1.xml',
                        `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:ex="${EXT_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/>${SAMPLE_EXT_LST}</chartsheet>`,
                    ),
                ).extLst,
            },
            {
                label: 'ExternalLinkPart',
                extLst: parseExternalLinkPart(
                    makePart(
                        '/xl/externalLinks/externalLink1.xml',
                        `<externalLink xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:ex="${EXT_NS}"><externalBook r:id="rId1"/>${SAMPLE_EXT_LST}</externalLink>`,
                    ),
                ).extLst,
            },
            {
                label: 'ThreadedCommentsPart',
                extLst: parseThreadedCommentsPart(
                    makePart(
                        '/xl/threadedComments/threadedComment1.xml',
                        `<ThreadedComments xmlns="${TC_NS}" xmlns:x="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}">${SAMPLE_TC_EXT_LST}</ThreadedComments>`,
                    ),
                ).extLst,
            },
            {
                label: 'PersonsPart',
                extLst: parsePersonsPart(
                    makePart(
                        '/xl/persons/person.xml',
                        `<personList xmlns="${TC_NS}" xmlns:x="${SPREADSHEET_NS}" xmlns:ex="${EXT_NS}">${SAMPLE_TC_EXT_LST}</personList>`,
                    ),
                ).extLst,
            },
        ];

        for (const { label, extLst } of cases) {
            expect(extLst, label).toHaveLength(2);
            const first = extLst[0];
            if (first?.type !== 'unknown') throw new Error(label);
            expect(first?.uri, label).toBe('{AAAA-1111}');
            expect(first?.node.child('item', EXT_NS)?.attr('k'), label).toBe('v');
            expect(first?.node.rawStr(), label).toContain('uri="{AAAA-1111}"');

            const second = extLst[1];
            if (second?.type !== 'unknown') throw new Error(label);
            expect(second?.uri, label).toBeUndefined();
            expect(second?.node.child('noUri', EXT_NS), label).toBeDefined();

            // 未知扩展树通过 XmlNode.toJSON() 保持无循环引用，可安全 JSON.stringify
            expect(() => JSON.stringify(extLst), label).not.toThrow();
        }
    });

    it('rejects unexpected children inside <extLst> and duplicate <extLst> containers', () => {
        expect(() =>
            parseWorkbookPart(
                makePart(
                    '/xl/workbook.xml',
                    `<workbook xmlns="${SPREADSHEET_NS}"><sheets/><extLst><bad/></extLst></workbook>`,
                ),
            ),
        ).toThrow(XlsxError);

        expect(() =>
            parseWorksheetPart(
                makePart(
                    '/xl/worksheets/sheet1.xml',
                    `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/><extLst/><extLst/></worksheet>`,
                ),
            ),
        ).toThrow(XlsxError);

        expect(() =>
            parseStylesPart(
                makePart(
                    '/xl/styles.xml',
                    `<styleSheet xmlns="${SPREADSHEET_NS}"><extLst><bad/></extLst></styleSheet>`,
                ),
            ),
        ).toThrow(XlsxError);

        expect(() =>
            parseSharedStringsPart(
                makePart(
                    '/xl/sharedStrings.xml',
                    `<sst xmlns="${SPREADSHEET_NS}"><extLst/><si><t>late</t></si></sst>`,
                ),
            ),
        ).toThrow(XlsxError);
    });
});

describe('工作簿计算特性扩展', () => {
    const uri = '{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}';
    const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures';
    const feature = '<c:feature name="microsoft.com:LET_WF"/>';
    const payload = (body: string) => `<c:calcFeatures>${body}</c:calcFeatures>`;
    function parse(body: string, id = uri) {
        return parseWorkbookPart(
            makePart(
                '/book.xml',
                `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:c="${ns}"><sheets/><extLst>
                <ext uri="${id}">${body}</ext>
                <ext uri="future">${payload(feature)}</ext>
            </extLst></workbook>`,
            ),
        );
    }
    it('按 URI 识别 Strict 工作簿扩展，保留名称原文和重复项', () => {
        const part = parse(
            payload(
                `${feature}<c:feature name="Microsoft.com:LET_WF"/><c:feature name=" _x0041_ "/><c:feature name=""/>${feature}`,
            ),
            uri.toLowerCase(),
        );
        const [known, unknown] = part.extLst;
        expect(known).toEqual({
            type: 'calcFeatures',
            uri: uri.toLowerCase(),
            features: [
                { name: 'microsoft.com:LET_WF' },
                { name: 'Microsoft.com:LET_WF' },
                { name: ' _x0041_ ' },
                { name: '' },
                { name: 'microsoft.com:LET_WF' },
            ],
        });
        expect(unknown?.type).toBe('unknown');
        if (unknown?.type === 'unknown') {
            expect(unknown.node.findFirst('feature')?.attr('name')).toBe('microsoft.com:LET_WF');
        }
        expect(part.xmlDocument().findFirst('calcFeatures')?.namespace).toBe(ns);
    });
    it.each([
        '',
        payload(''),
        payload(feature).repeat(2),
        `${payload(feature)}<other/>`,
        `<calcFeatures>${feature}</calcFeatures>`,
        '<c:other/>',
        payload('<feature name="A"/>'),
        payload('<c:feature/>'),
        payload('<c:feature c:name="A"/>'),
        payload('<c:feature name="A"><c:extra/></c:feature>'),
        payload(`${feature}<c:other/>`),
    ])('拒绝计算特性载荷的非法结构 %#', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/book.xml' }),
        );
    });
});

describe('部件内各声明的扩展', () => {
    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])('不混用其他变体的扩展，%s', (ns) => {
        const other = ns === SPREADSHEET_NS ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
        const attrs = `xmlns="${ns}" xmlns:o="${other}"`;
        const ext =
            '<extLst><o:ext uri="wrong"/><ext uri="ok"><o:payload/></ext></extLst><o:extLst/>';
        const sheet = parseWorksheetPart(
            makePart(
                'sheet.xml',
                `<worksheet ${attrs}><sheetData><row><c>${ext}</c></row></sheetData></worksheet>`,
            ),
        );
        const styles = parseStylesPart(
            makePart(
                'styles.xml',
                `<styleSheet ${attrs}><dxfs><dxf>${ext}</dxf></dxfs></styleSheet>`,
            ),
        );
        const table = parseTablePart(
            makePart(
                'table.xml',
                `<table ${attrs} id="1" displayName="T1" ref="A1:A2"><tableColumns><tableColumn id="1" name="Col1">${ext}</tableColumn></tableColumns></table>`,
            ),
        );
        for (const host of [
            sheet.rows.get(1)?.cells.get(1),
            styles.dxfs[0],
            table.tableColumns[0],
        ]) {
            expect(host?.extLst.map((e) => e.uri)).toEqual(['ok']);
            const entry = host?.extLst[0];
            if (entry?.type !== 'unknown') throw new Error('缺少未知扩展');
            expect(entry.node.child('payload', other)).toBeDefined();
        }
    });

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '区分条目扩展和上层扩展，保留前缀、原序及缺失的 URI，%s',
        (ns) => {
            const attrs = `xmlns="${ns}" xmlns:ex="${EXT_NS}"`;
            const ext = SAMPLE_EXT_LST;
            const wb = parseWorkbookPart(
                makePart(
                    'book.xml',
                    `<workbook ${attrs}><bookViews><workbookView>${ext}</workbookView></bookViews><sheets/></workbook>`,
                ),
            );
            const ws = parseWorksheetPart(
                makePart(
                    'sheet.xml',
                    `<worksheet ${attrs}>
            <sheetViews><sheetView workbookViewId="0"><selection/>${ext}</sheetView></sheetViews>
            <sheetData><row r="1"><c r="A1"><v>1</v>${ext}</c><c r="B1"><ex:extLst/></c>${ext}</row><row/></sheetData>
            <conditionalFormatting sqref="A1"><cfRule type="iconSet" priority="1"><iconSet>
                <cfvo type="num" val="1">${ext}</cfvo><cfvo type="max"/><cfvo type="max"/>
            </iconSet></cfRule>${ext}</conditionalFormatting>
        </worksheet>`,
                ),
            );
            const cs = parseChartsheetPart(
                makePart(
                    'chart.xml',
                    `<chartsheet ${attrs} xmlns:r="${ns === SPREADSHEET_NS ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS}"><sheetViews><sheetView workbookViewId="0">${ext}</sheetView></sheetViews><drawing r:id="drawing"/></chartsheet>`,
                ),
            );
            const styles = parseStylesPart(
                makePart(
                    'styles.xml',
                    `<styleSheet ${attrs}><cellStyleXfs><xf>${ext}</xf></cellStyleXfs><cellXfs><xf><alignment/>${ext}</xf></cellXfs><dxfs><dxf>${ext}</dxf></dxfs></styleSheet>`,
                ),
            );
            const table = parseTablePart(
                makePart(
                    'table.xml',
                    `<table ${attrs} id="1" displayName="T1" ref="A1:A2"><tableColumns><tableColumn id="1" name="Col1"><xmlColumnPr mapId="1" xpath="/item" xmlDataType="string">${ext}</xmlColumnPr>${ext}</tableColumn></tableColumns></table>`,
                ),
            );
            const row = ws.rows.get(1);
            const cf = ws.conditionalFormattings[0];
            for (const host of [
                wb.bookViews[0],
                ws.sheetViews[0],
                cs.sheetViews[0],
                row,
                row?.cells.get(1),
                cf,
                cf?.cfRules[0]?.iconSet?.cfvos[0],
                styles.cellStyleXfs[0],
                styles.cellXfs[0],
                styles.dxfs[0],
                table.tableColumns[0],
                table.tableColumns[0]?.xmlColumnPr,
            ]) {
                expect(host?.extLst.map((e) => e.uri)).toEqual(['{AAAA-1111}', undefined]);
                const entry = host?.extLst[0];
                if (entry?.type !== 'unknown') throw new Error('缺少未知扩展');
                expect(entry.node.child('item', EXT_NS)?.attr('k')).toBe('v');
            }
            expect(row?.cells.get(2)?.extLst).toEqual([]);
            expect(ws.rows.get(2)?.extLst).toEqual([]);
            expect(row?.cells.get(2)?.extLst).toBe(ws.rows.get(2)?.extLst);
            expect(Object.isFrozen(ws.rows.get(2)?.extLst)).toBe(true);
            expect(ws.extLst).toEqual([]);
            expect(cf?.cfRules[0]?.extLst).toEqual([]);
            expect(table.extLst).toEqual([]);
        },
    );

    it.each([
        '<sheetData><row><extLst/><c/></row></sheetData>',
        '<sheetData><row><extLst/><unexpected/></row></sheetData>',
        '<sheetData><row><c><extLst/><v>1</v></c></row></sheetData>',
        '<sheetData><row><c><extLst/><extLst/></c></row></sheetData>',
        '<sheetData><row><extLst><bad/></extLst></row></sheetData>',
        '<sheetViews><sheetView workbookViewId="0"><extLst/><selection/></sheetView></sheetViews><sheetData/>',
        '<sheetData/><conditionalFormatting><extLst/><cfRule type="expression" priority="1"/></conditionalFormatting>',
        '<sheetData/><conditionalFormatting><cfRule type="iconSet" priority="1"><iconSet><cfvo type="num"><extLst/><extLst/></cfvo><cfvo type="max"/><cfvo type="max"/></iconSet></cfRule></conditionalFormatting>',
    ])('拒绝重复、乱序或结构损坏的工作表扩展 %#', (body) => {
        expect(() =>
            parseWorksheetPart(
                makePart('sheet.xml', `<worksheet xmlns="${SPREADSHEET_NS}">${body}</worksheet>`),
            ),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_WORKSHEET', path: '/sheet.xml' }));
    });

    it('沿用各自部件的错误码', () => {
        expect(() =>
            parseWorkbookPart(
                makePart(
                    'book.xml',
                    `<workbook xmlns="${SPREADSHEET_NS}"><bookViews><workbookView><extLst/><extLst/></workbookView></bookViews><sheets/></workbook>`,
                ),
            ),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_WORKBOOK' }));
        expect(() =>
            parseStylesPart(
                makePart(
                    'styles.xml',
                    `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><extLst/><alignment/></xf></cellXfs></styleSheet>`,
                ),
            ),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_STYLES' }));
        expect(() =>
            parseTablePart(
                makePart(
                    'table.xml',
                    `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T1" ref="A1:A2"><tableColumns><tableColumn id="1" name="Col1"><extLst><bad/></extLst></tableColumn></tableColumns></table>`,
                ),
            ),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_TABLE' }));
        expect(() =>
            parseChartsheetPart(
                makePart(
                    'chart.xml',
                    `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetViews><sheetView workbookViewId="0"><extLst/><extLst/></sheetView></sheetViews><drawing r:id="d"/></chartsheet>`,
                ),
            ),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_CHARTSHEET' }));
    });
});
