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
import { parseWorkbookPart } from '../../../src/parts/workbook/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function makePart(path: string, xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        [path.slice(1)]: strToU8(xml),
    });
    const part = openPackage(archive).part(path);
    if (part === undefined) {
        throw new Error(`missing part ${path}`);
    }
    return part;
}

describe('parts/workbook (parseWorkbookPart)', () => {
    it('faithfully parses workbookPr, all <sheet> refs (incl. omitted state), and lazy xmlDocument()', () => {
        const part = makePart(
            '/xl/workbook.xml',
            `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
                <fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="11129" codeName="{12345678-ABCD-1234-ABCD-1234567890AB}"/>
                <workbookPr date1904="true" showObjects="placeholders" filterPrivacy="1" updateLinks="never" codeName="ThisWorkbook" hidePivotFieldList="1" defaultThemeVersion="202300"/>
                <workbookProtection lockStructure="1" lockWindows="0" workbookAlgorithmName="SHA-512" workbookHashValue="AAAA" workbookSaltValue="" workbookSpinCount="100000"/>
                <bookViews>
                    <workbookView xWindow="-100" yWindow="200" windowWidth="24000" windowHeight="18000" activeTab="1" visibility="visible" showSheetTabs="1"/>
                </bookViews>
                <sheets>
                    <sheet name="Data_x005F_x0041_" sheetId="01" r:id="rId1"/>
                    <sheet name="Hidden" sheetId=" +2 " state="hidden" r:id="rId2"/>
                    <sheet name="ChartTab" sheetId="9" state="visible" r:id="rId3"/>
                </sheets>
                <externalReferences>
                    <externalReference r:id="rId10"/>
                </externalReferences>
                <definedNames>
                    <definedName name="Sales_x0020_Total" comment="Sum_x0020_col" localSheetId="0" hidden="1" function="0" vbProcedure="1" xlm="0" functionGroupId="14" shortcutKey="k" publishToServer="1" workbookParameter="0">Data!$A$2:$A$3</definedName>
                    <definedName name="EmptyName"/>
                </definedNames>
                <calcPr calcId="191029" calcMode="manual" fullCalcOnLoad="1" refMode="R1C1" iterate="1" iterateCount="50" iterateDelta="0.0001"/>
            </workbook>`,
        );

        const parsed = parseWorkbookPart(part);
        expect(parsed.path).toBe('/xl/workbook.xml');
        expect(parsed.rawPart).toBe(part);
        expect(parsed.fileVersion).toEqual({
            appName: 'xl',
            lastEdited: '7',
            lowestEdited: '7',
            rupBuild: '11129',
            codeName: '{12345678-ABCD-1234-ABCD-1234567890AB}',
        });
        expect(parsed.workbookPr).toEqual({
            date1904: true,
            showObjects: 'placeholders',
            showBorderUnselectedTables: undefined,
            filterPrivacy: true,
            promptedSolutions: undefined,
            showInkAnnotation: undefined,
            backupFile: undefined,
            saveExternalLinkValues: undefined,
            updateLinks: 'never',
            codeName: 'ThisWorkbook',
            hidePivotFieldList: true,
            showPivotChartFilter: undefined,
            allowRefreshQuery: undefined,
            publishItems: undefined,
            checkCompatibility: undefined,
            autoCompressPictures: undefined,
            refreshAllConnections: undefined,
            defaultThemeVersion: 202300,
        });
        expect(parsed.workbookProtection).toEqual({
            workbookPassword: undefined,
            workbookPasswordCharacterSet: undefined,
            revisionsPassword: undefined,
            revisionsPasswordCharacterSet: undefined,
            lockStructure: true,
            lockWindows: false,
            lockRevision: undefined,
            revisionsAlgorithmName: undefined,
            revisionsHashValue: undefined,
            revisionsSaltValue: undefined,
            revisionsSpinCount: undefined,
            workbookAlgorithmName: 'SHA-512',
            workbookHashValue: 'AAAA',
            workbookSaltValue: '',
            workbookSpinCount: 100000,
        });
        expect(parsed.externalReferences).toEqual([{ rId: 'rId10' }]);
        expect(parsed.bookViews).toEqual([
            {
                visibility: 'visible',
                minimized: undefined,
                showHorizontalScroll: undefined,
                showVerticalScroll: undefined,
                showSheetTabs: true,
                xWindow: -100,
                yWindow: 200,
                windowWidth: 24000,
                windowHeight: 18000,
                tabRatio: undefined,
                firstSheet: undefined,
                activeTab: 1,
                autoFilterDateGrouping: undefined,
            },
        ]);
        expect(parsed.calcPr).toEqual({
            calcId: 191029,
            calcMode: 'manual',
            fullCalcOnLoad: true,
            refMode: 'R1C1',
            iterate: true,
            iterateCount: 50,
            iterateDelta: 0.0001,
            fullPrecision: undefined,
            calcCompleted: undefined,
            calcOnSave: undefined,
            concurrentCalc: undefined,
            concurrentManualCount: undefined,
            forceFullCalc: undefined,
        });
        expect(parsed.sheets).toEqual([
            { name: 'Data_x0041_', sheetId: 1, state: undefined, rId: 'rId1' },
            { name: 'Hidden', sheetId: 2, state: 'hidden', rId: 'rId2' },
            { name: 'ChartTab', sheetId: 9, state: 'visible', rId: 'rId3' },
        ]);
        expect(parsed.definedNames).toEqual([
            {
                name: 'Sales Total',
                text: 'Data!$A$2:$A$3',
                comment: 'Sum col',
                customMenu: undefined,
                description: undefined,
                help: undefined,
                statusBar: undefined,
                localSheetId: 0,
                hidden: true,
                function: false,
                vbProcedure: true,
                xlm: false,
                functionGroupId: 14,
                shortcutKey: 'k',
                publishToServer: true,
                workbookParameter: false,
            },
            {
                name: 'EmptyName',
                text: '',
                comment: undefined,
                customMenu: undefined,
                description: undefined,
                help: undefined,
                statusBar: undefined,
                localSheetId: undefined,
                hidden: undefined,
                function: undefined,
                vbProcedure: undefined,
                xlm: undefined,
                functionGroupId: undefined,
                shortcutKey: undefined,
                publishToServer: undefined,
                workbookParameter: undefined,
            },
        ]);

        const raw = parsed.xmlDocument();
        expect(raw.root.name).toBe('workbook');
        expect(parsed.xmlDocument()).toBe(raw);
    });

    it('handles omitted workbookPr/sheets and rejects invalid root or attributes', () => {
        const minimal = parseWorkbookPart(
            makePart('/xl/workbook.xml', `<workbook xmlns="${SPREADSHEET_NS}"/>`),
        );
        expect(minimal.fileVersion).toBeUndefined();
        expect(minimal.workbookPr).toBeUndefined();
        expect(minimal.workbookProtection).toBeUndefined();
        expect(minimal.bookViews).toEqual([]);
        expect(minimal.sheets).toEqual([]);
        expect(minimal.externalReferences).toEqual([]);
        expect(minimal.pivotCaches).toEqual([]);
        expect(minimal.definedNames).toEqual([]);
        expect(minimal.calcPr).toBeUndefined();

        const transitionalProt = parseWorkbookPart(
            makePart(
                '/xl/workbook.xml',
                `<workbook xmlns="${SPREADSHEET_NS}"><workbookProtection workbookPassword="12AB" revisionsPassword="00FF" lockRevision="1"/></workbook>`,
            ),
        );
        expect(transitionalProt.workbookProtection).toMatchObject({
            workbookPassword: '12AB',
            revisionsPassword: '00FF',
            lockRevision: true,
        });

        const badCases = [
            `<notWorkbook xmlns="${SPREADSHEET_NS}"/>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><fileVersion codeName="bad-guid"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><fileVersion codeName="&#xA0;{12345678-ABCD-1234-ABCD-1234567890AB}"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><fileVersion/><fileVersion/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookPr date1904="yes"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookPr showObjects="bad"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookPr updateLinks="bad"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookPr defaultThemeVersion="4294967296"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookProtection workbookPassword="123"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookProtection workbookPassword="&#xA0;12AB"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_STRICT_NS}"><workbookProtection workbookPassword="12AB"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_STRICT_NS}"><workbookProtection workbookPasswordCharacterSet="UTF-8"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookProtection workbookHashValue="AA&#xA0;AA"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookProtection/><workbookProtection/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><externalReferences/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><externalReferences><externalReference/></externalReferences></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="0" r:id="rId1"/></sheets></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="4294967296" r:id="rId1"/></sheets></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" state="bad" r:id="rId1"/></sheets></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><workbookPr/><workbookPr/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets><sheets/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><definedNames/><definedNames/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><definedNames><definedName>1</definedName></definedNames></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><definedNames><definedName name="X" localSheetId="-1">1</definedName></definedNames></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><definedNames><definedName name="X" hidden="yes">1</definedName></definedNames></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><bookViews/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><bookViews><workbookView visibility="bad"/></bookViews></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><calcPr/><calcPr/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><calcPr calcMode="bad"/></workbook>`,
            `<workbook xmlns="${SPREADSHEET_NS}"><calcPr refMode="bad"/></workbook>`,
        ];

        for (const xml of badCases) {
            try {
                parseWorkbookPart(makePart('/xl/workbook.xml', xml));
                expect.unreachable(`expected INVALID_WORKBOOK for ${xml}`);
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_WORKBOOK');
            }
        }
    });
});

describe('工作簿透视缓存引用', () => {
    function read(children: string) {
        return parseWorkbookPart(
            makePart(
                '/xl/book.xml',
                `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:rel="${OFFICE_REL_STRICT_NS}" xmlns:other="urn:other">${children}</workbook>`,
            ),
        );
    }

    it('保留声明顺序、零值和无符号上界，读取时无需解析关系目标', () => {
        const wb = read(`<pivotCaches>
            <pivotCache cacheId="4294967295" rel:id="cacheSales"/>
            <other:pivotCache cacheId="3" rel:id="ignored"/>
            <pivotCache cacheId="+000" rel:id="refB"/>
        </pivotCaches>`);
        expect(wb.pivotCaches).toEqual([
            { cacheId: 4294967295, rId: 'cacheSales' },
            { cacheId: 0, rId: 'refB' },
        ]);
        expect(wb.rawPart.resolveRel('cacheSales')).toBeUndefined();
    });

    it.each([
        '<pivotCaches><pivotCache cacheId="1" rel:id="a"/><sheet/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="1" rel:id="a"><pivotCache cacheId="2" rel:id="b"/></pivotCache></pivotCaches>',
        '<pivotCaches/>',
        '<pivotCaches><other:pivotCache cacheId="1" rel:id="a"/></pivotCaches>',
        '<pivotCaches><pivotCache rel:id="a"/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="-1" rel:id="a"/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="4294967296" rel:id="a"/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="1.0" rel:id="a"/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="0" id="a"/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="1" other:id="a"/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="1" rel:id=""/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="1" rel:id=" "/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="1" rel:id="a"/><pivotCache cacheId="01" rel:id="b"/></pivotCaches>',
        '<pivotCaches><pivotCache cacheId="1" rel:id="a"/></pivotCaches>'.repeat(2),
    ])('拒绝非法容器或缓存声明 %#', (body) => {
        expect(() => read(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKBOOK',
                path: '/xl/book.xml',
            }),
        );
    });
});

describe('工作簿自定义视图', () => {
    const guid = '{AB012345-6789-ABCD-EF01-234567890123}';
    const attrs = `name="A_x0020_B" guid="${guid}" activeSheetId="8"`;
    const view = `<customWorkbookView ${attrs}/>`;
    function parse(body: string) {
        return parseWorkbookPart(
            makePart(
                '/xl/workbook.xml',
                `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:x="urn:test">${body}</workbook>`,
            ),
        ).customWorkbookViews;
    }
    it('区分活动工作表 ID 和索引，保留 Office 可省略的窗口尺寸', () => {
        expect(parse('')).toEqual([]);
        const [v] = parse(
            `<customWorkbookViews><x:customWorkbookView/>${view}</customWorkbookViews>`,
        );
        expect(v).toMatchObject({
            name: 'A B',
            guid,
            activeSheetId: 8,
            windowWidth: undefined,
            windowHeight: undefined,
            showComments: undefined,
            showSheetTabs: undefined,
            extLst: [],
        });
    });
    it('保留显式标志、带符号的窗口位置和视图内的未知扩展', () => {
        const [v] =
            parse(`<customWorkbookViews><customWorkbookView ${attrs} autoUpdate="true" mergeInterval="0"
            changesSavedWin="0" onlySync="0" personalView="1" includePrintSettings="1" includeHiddenRowCol="false"
            maximized="true" minimized="0" showHorizontalScroll="1" showVerticalScroll="0" showSheetTabs="1"
            xWindow="-9" yWindow="+23" windowWidth="0" windowHeight="200" tabRatio="600" showFormulaBar="1"
            showStatusbar="0" showComments="commIndAndComment" showObjects="placeholders">
            <extLst><ext uri="u"><x:item/></ext></extLst></customWorkbookView></customWorkbookViews>`);
        expect(v).toMatchObject({
            autoUpdate: true,
            mergeInterval: 0,
            changesSavedWin: false,
            onlySync: false,
            personalView: true,
            includePrintSettings: true,
            includeHiddenRowCol: false,
            maximized: true,
            minimized: false,
            showHorizontalScroll: true,
            showVerticalScroll: false,
            showSheetTabs: true,
            xWindow: -9,
            yWindow: 23,
            windowWidth: 0,
            windowHeight: 200,
            tabRatio: 600,
            showFormulaBar: true,
            showStatusbar: false,
            showComments: 'commIndAndComment',
            showObjects: 'placeholders',
        });
        expect(v?.extLst[0]?.node.child('item', 'urn:test')?.name).toBe('item');
    });
    it.each([
        '',
        '<wrong/>',
        view + view,
        view.replace('name=', 'other='),
        view.replace('activeSheetId=', 'other='),
        view.replace(guid, guid.toLowerCase()),
        view.replace('guid=', 'other='),
        ...[
            'mergeInterval="-1"',
            'windowHeight="4294967296"',
            'xWindow="-2147483649"',
            'minimized="yes"',
            'tabRatio="1.1"',
            'showObjects="other"',
            'showComments="all"',
        ].map((a) => `<customWorkbookView ${attrs} ${a}/>`),
        `<customWorkbookView ${attrs}><extLst/><extLst/></customWorkbookView>`,
        `<customWorkbookView ${attrs}><bookViews/></customWorkbookView>`,
    ])('拒绝非法自定义视图 %s', (body) => {
        expect(() => parse(`<customWorkbookViews>${body}</customWorkbookViews>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/workbook.xml' }),
        );
    });
    it('拒绝重复或乱序的容器', () => {
        const v = `<customWorkbookViews>${view}</customWorkbookViews>`;
        for (const body of [v + v, `${v}<calcPr/>`, `<extLst/>${v}`])
            expect(() => parse(body)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKBOOK' }),
            );
    });
});
