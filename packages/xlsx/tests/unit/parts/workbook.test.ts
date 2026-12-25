import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
    X14,
    X15,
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
    it('仅为活动页签 -1 和可见性 show 记录原文，仍拒绝非法 sheetId', () => {
        const xml = `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
            <bookViews><workbookView activeTab="-1"/></bookViews>
            <sheets><sheet name="Data" sheetId="1" state="show" r:id="rId1"/></sheets>
        </workbook>`;
        const parse = (raw: string) => parseWorkbookPart(makePart('/xl/workbook.xml', raw));
        const part = parse(xml);
        expect(part.bookViews[0]?.activeTab).toBeUndefined();
        expect(part.sheets[0]?.state).toBeUndefined();
        expect(part.diagnostics).toMatchObject([
            {
                code: 'INVALID_VALUE',
                element: 'workbookView',
                attribute: 'activeTab',
                rawValue: '-1',
            },
            { code: 'INVALID_VALUE', element: 'sheet', attribute: 'state', rawValue: 'show' },
        ]);
        for (const invalid of [
            xml.replace('-1', '-2'),
            xml.replace('show', 'Show'),
            xml.replace('sheetId="1"', 'sheetId="0"'),
        ]) {
            expect(() => parse(invalid)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKBOOK' }),
            );
        }
    });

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
                extLst: [],
                uid: undefined,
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

describe('工作簿窗口视图 tabRatio', () => {
    function read(raw: string) {
        return parseWorkbookPart(
            makePart(
                '/xl/book.xml',
                `<workbook xmlns="${SPREADSHEET_NS}"><bookViews><workbookView tabRatio="${raw}"/></bookViews></workbook>`,
            ),
        );
    }

    it.each(['937.1446608776012', '0.5'])('小数 %s 在诊断中保留原文', (rawValue) => {
        const part = read(rawValue);
        expect(part.bookViews[0]?.tabRatio).toBeUndefined();
        expect(part.diagnostics).toStrictEqual([
            {
                code: 'INVALID_VALUE',
                path: '/xl/book.xml',
                message: 'Expected unsignedInt for tabRatio on <workbookView>',
                element: 'workbookView',
                attribute: 'tabRatio',
                rawValue,
            },
        ]);
    });

    it('合法整数原样读取且无诊断', () => {
        const part = read('937');
        expect(part.bookViews[0]?.tabRatio).toBe(937);
        expect(part.diagnostics).toEqual([]);
    });

    it.each(['-1', 'abc', '', '-0.5', '1e2', '4294967296'])('其他非法写法 %s 仍报错', (raw) => {
        expect(() => read(raw)).toThrowError(expect.objectContaining({ code: 'INVALID_WORKBOOK' }));
    });
});

describe('工作簿透视表与透视缓存引用', () => {
    function read(children: string) {
        return parseWorkbookPart(
            makePart(
                '/xl/book.xml',
                `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:rel="${OFFICE_REL_STRICT_NS}"
                    xmlns:other="urn:other" xmlns:x14="${X14}" xmlns:x15="${X15}">${children}</workbook>`,
            ),
        );
    }

    const x14 = '{876F7934-8845-4945-9796-88D515C7AA90}';
    const x15 = '{841E416B-1EF1-43b6-AB56-02D37102CBD5}';
    const ref = '<pivotCache cacheId="0" rel:id="a"/>';
    const sameId = '<pivotCache cacheId="00" rel:id="b"/>';
    const standard = `<pivotCaches>${ref}</pivotCaches>`;
    const ext = (uri: string, body: string) => `<ext uri="${uri}">${body}</ext>`;
    const ext14 = ext(x14, `<x14:pivotCaches>${sameId}</x14:pivotCaches>`);
    const ext15 = ext(x15, `<x15:pivotCaches>${ref}</x15:pivotCaches>`);

    describe('x15 透视表引用', () => {
        const uri = '{983426d0-5260-488c-9760-48f4b6ac55f4}';
        const container = (body: string) =>
            `<x15:pivotTableReferences>${body}</x15:pivotTableReferences>`;
        const item = '<x15:pivotTableReference rel:id=" a "/>';

        it('保留 URI 大小写、Strict 关系标识原文和重复位置，未知扩展保留 XML', () => {
            const payload = container(`${item}<x15:pivotTableReference rel:id="b"/>${item}`);
            const [known, unknown] = read(
                `<extLst>${ext(uri, payload)}${ext('other', payload)}</extLst>`,
            ).extLst;
            expect(known).toEqual({
                type: 'pivotTableReferences',
                uri,
                pivotTableReferences: [{ rId: ' a ' }, { rId: 'b' }, { rId: ' a ' }],
            });
            expect(unknown).toMatchObject({ type: 'unknown', uri: 'other' });
            if (unknown?.type === 'unknown')
                expect(unknown.node.child('pivotTableReferences')?.namespace).toBe(X15);
        });

        it.each([
            '',
            '<x15:pivotTableReferences/>',
            container(item).repeat(2),
            `<x14:pivotTableReferences>${item}</x14:pivotTableReferences>`,
            container(`${item}<other:pivotTableReference rel:id="b"/>`),
            container('<x15:other rel:id="a"/>'),
            container('<x15:pivotTableReference/>'),
            container('<x15:pivotTableReference id="a"/>'),
            container('<x15:pivotTableReference rel:id=""/>'),
            container('<x15:pivotTableReference rel:id=" &#9;&#13;&#10;"/>'),
            container('<x15:pivotTableReference rel:id="a"><other:x/></x15:pivotTableReference>'),
            container('<x15:pivotTableReference rel:id="a">text</x15:pivotTableReference>'),
        ])('拒绝非法透视表引用载荷 %#', (payload) => {
            expect(() => read(`<extLst>${ext(uri, payload)}</extLst>`)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/book.xml' }),
            );
        });
    });

    it.each([
        `${standard}<extLst>${ext14}</extLst>`,
        `${standard}<extLst>${ext15}</extLst>`,
        `<extLst>${ext14}${ext15}</extLst>`,
        `<extLst>${ext15}${ext15}</extLst>`,
    ])('按数值拒绝跨容器重复的 cacheId %#', (body) => {
        expect(() => read(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/book.xml' }),
        );
    });

    describe.each([
        ['x14', x14, 'x15'],
        ['x15', x15, 'x14'],
    ] as const)('%s 透视缓存扩展', (prefix, uri, other) => {
        const container = (body: string) =>
            `<${prefix}:pivotCaches>${body}</${prefix}:pivotCaches>`;
        it.each([
            '',
            `<${prefix}:pivotCaches/>`,
            `<${prefix}:other>${ref}</${prefix}:other>`,
            `<${other}:pivotCaches>${ref}</${other}:pivotCaches>`,
            container(ref) + container('<pivotCache cacheId="1" rel:id="b"/>'),
            container(ref + sameId),
            container(`<${prefix}:pivotCache cacheId="0" rel:id="a"/>`),
            container(`${ref}<sheet/>`),
            container('<pivotCache rel:id="a"/>'),
            container('<pivotCache cacheId="4294967296" rel:id="a"/>'),
            container('<pivotCache cacheId="-1" rel:id="a"/>'),
            container('<pivotCache cacheId="0"/>'),
            container('<pivotCache cacheId="0" id="a"/>'),
            container('<pivotCache cacheId="0" rel:id=" "/>'),
        ])('拒绝非法载荷或引用 %#', (payload) => {
            expect(() => read(`<extLst>${ext(uri, payload)}</extLst>`)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/book.xml' }),
            );
        });
    });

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

describe('工作簿属性和兼容版本扩展', () => {
    const x14 = '{79F54976-1DA5-4618-B147-4CDE4B953A38}';
    const x15 = '{140A7094-0E35-4892-8432-C4D2E57EDEB5}';
    const version = '{D14903EA-33C4-47F7-8F05-3474C54BE107}';
    function ext(uri: string, xml: string) {
        return `<ext uri="${uri}">${xml}</ext>`;
    }
    function read(xml: string) {
        return parseWorkbookPart(
            makePart(
                '/custom/book.xml',
                `<workbook xmlns="${SPREADSHEET_STRICT_NS}"
          xmlns:a="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
          xmlns:b="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
          xmlns:v="http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion">
          <workbookPr date1904="1"/><sheets/><extLst>${xml}</extLst></workbook>`,
            ),
        );
    }
    it('按 URI 与命名空间区分标准属性和两种同名扩展，保留顺序、显式值与未知载荷', () => {
        const book = read(
            ext(x15.toLowerCase(), '<b:workbookPr chartTrackingRefBase="0"/>') +
                ext('other', '<a:workbookPr/>') +
                ext(
                    x14,
                    '<a:workbookPr discardImageEditData="false" accuracyVersion="+0" defaultImageDpi="096"/>',
                ) +
                ext(version, '<v:version warnBelowVersion="1" setVersion="1"/>'),
        );
        expect(book.workbookPr?.date1904).toBe(true);
        expect(book.extLst).toMatchObject([
            { type: 'x15WorkbookPr', uri: x15.toLowerCase(), chartTrackingRefBase: false },
            { type: 'unknown', uri: 'other' },
            {
                type: 'x14WorkbookPr',
                defaultImageDpi: 96,
                discardImageEditData: false,
                accuracyVersion: 0,
            },
            { type: 'workbookCompatibilityVersion', warnBelowVersion: 1, setVersion: 1 },
        ]);
        const unknown = book.extLst[1];
        if (unknown?.type !== 'unknown') throw new Error('缺少未知扩展');
        expect(unknown.node.findFirst('workbookPr')).toBeDefined();
        expect(book.xmlDocument().findFirst('version')?.attr('setVersion')).toBe('1');
    });
    it('空载荷不补默认属性，允许只声明一项版本以及无符号整数上界', () => {
        expect(
            read(
                ext(x14, '<a:workbookPr/>') +
                    ext(x15, '<b:workbookPr/>') +
                    ext(version, '<v:version/>'),
            ).extLst,
        ).toStrictEqual([
            {
                type: 'x14WorkbookPr',
                uri: x14,
                defaultImageDpi: undefined,
                discardImageEditData: undefined,
                accuracyVersion: undefined,
            },
            { type: 'x15WorkbookPr', uri: x15, chartTrackingRefBase: undefined },
            {
                type: 'workbookCompatibilityVersion',
                uri: version,
                setVersion: undefined,
                warnBelowVersion: undefined,
            },
        ]);
        expect(
            read(ext(version, '<v:version warnBelowVersion="4294967295"/>')).extLst[0],
        ).toMatchObject({ setVersion: undefined, warnBelowVersion: 4294967295 });
        expect(
            read(ext(version, '<v:version setVersion="2" warnBelowVersion="0"/>')).extLst[0],
        ).toMatchObject({ setVersion: 2, warnBelowVersion: 0 });
    });
    it.each([0, 200, 220, 330, 32767, 4294967295])('保留显式声明的 defaultImageDpi=%i', (dpi) => {
        const book = read(ext(x14, `<a:workbookPr defaultImageDpi="${dpi}"/>`));
        expect(book.extLst[0]).toMatchObject({ type: 'x14WorkbookPr', defaultImageDpi: dpi });
    });
    it.each([
        [x14, ''],
        [x14, '<b:workbookPr/>'],
        [x14, '<a:workbookPr/><a:workbookPr/>'],
        [x14, '<a:workbookPr defaultImageDpi="-1"/>'],
        [x14, '<a:workbookPr defaultImageDpi="1.5"/>'],
        [x14, '<a:workbookPr defaultImageDpi="HD"/>'],
        [x14, '<a:workbookPr defaultImageDpi="4294967296"/>'],
        [x14, '<a:workbookPr accuracyVersion="-1"/>'],
        [x14, '<a:workbookPr discardImageEditData="on"/>'],
        [x14, '<a:workbookPr><a:x/></a:workbookPr>'],
        [x15, '<a:workbookPr/>'],
        [x15, '<b:workbookPr chartTrackingRefBase="2"/>'],
        [x15, '<b:workbookPr><b:x/></b:workbookPr>'],
        [version, '<version/>'],
        [version, '<v:version setVersion="1" warnBelowVersion="2"/>'],
        [version, '<v:version warnBelowVersion="-1"/>'],
        [version, '<v:version setVersion="4294967296"/>'],
        [version, '<v:version><v:x/></v:version>'],
    ])('拒绝不符合声明的 %s %s', (uri, payload) => {
        expect(() => read(ext(uri, payload))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/custom/book.xml' }),
        );
    });
});

describe('工作簿文件共享设置', () => {
    const path = '/xl/workbook.xml';
    function read(body: string, ns: string = SPREADSHEET_NS) {
        return parseWorkbookPart(
            makePart(
                path,
                `<workbook xmlns="${ns}" xmlns:f="urn:foreign">${body}<sheets/></workbook>`,
            ),
        ).fileSharing;
    }

    it('区分省略、空元素和显式假值，忽略外部命名空间的同名声明', () => {
        expect(read('<f:fileSharing/>')).toBeUndefined();
        expect(read('<fileSharing f:userName="x"><f:extra/></fileSharing>')).toStrictEqual({
            readOnlyRecommended: undefined,
            userName: undefined,
            reservationPassword: undefined,
            algorithmName: undefined,
            hashValue: undefined,
            saltValue: undefined,
            spinCount: undefined,
        });
        expect(read('<fileSharing readOnlyRecommended="0" userName=""/>')).toMatchObject({
            readOnlyRecommended: false,
            userName: '',
        });
    });

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '按属性类型解码并保留声明，不检查保护效果 (%s)',
        (ns) => {
            const info = read(
                `<fileVersion appName="xl"/><fileSharing readOnlyRecommended=" true " userName=" A_x000D_B "
            algorithmName="A_x005F_x0041_" hashValue="AQ&#10;I=" saltValue=" /w== " spinCount=" +04294967295 "/><workbookPr/>`,
                ns,
            );
            expect(info).toStrictEqual({
                readOnlyRecommended: true,
                userName: ' A\rB ',
                reservationPassword: undefined,
                algorithmName: 'A_x0041_',
                hashValue: 'AQI=',
                saltValue: '/w==',
                spinCount: 4294967295,
            });
            expect(
                read('<fileSharing hashValue="" saltValue="" spinCount="0"/>', ns),
            ).toMatchObject({ hashValue: '', saltValue: '', spinCount: 0 });
        },
    );

    it('Transitional 旧式值保留前导零和大小写，不强制搭配用户名或排除其他声明', () => {
        expect(read('<fileSharing reservationPassword=" 0aB9 " hashValue="AAAA"/>')).toMatchObject({
            reservationPassword: '0aB9',
            hashValue: 'AAAA',
            userName: undefined,
        });
    });

    it('Strict 拒绝旧式属性', () => {
        expect(() =>
            read('<fileSharing reservationPassword="0000"/>', SPREADSHEET_STRICT_NS),
        ).toThrow(expect.objectContaining({ code: 'INVALID_WORKBOOK', path }));
    });

    it.each([
        '<fileSharing/><fileSharing/>',
        '<workbookPr/><fileSharing/>',
        '<fileSharing/><fileVersion/>',
        '<fileSharing><other/></fileSharing>',
        '<fileSharing readOnlyRecommended="yes"/>',
        '<fileSharing readOnlyRecommended="true&#160;"/>',
        '<fileSharing reservationPassword="ABC"/>',
        '<fileSharing reservationPassword="ZZZZ"/>',
        '<fileSharing reservationPassword="&#160;FFFF"/>',
        '<fileSharing hashValue="AB=="/>',
        '<fileSharing hashValue="AAA"/>',
        '<fileSharing saltValue="AAB="/>',
        '<fileSharing saltValue="AA&#160;AA"/>',
        '<fileSharing spinCount="-1"/>',
        '<fileSharing spinCount="4294967296"/>',
        '<fileSharing spinCount="&#160;0"/>',
    ])('拒绝非法结构或词法 %s', (xml) => {
        expect(() => read(xml)).toThrow(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path }),
        );
    });
});

describe('工作簿视图标识', () => {
    const uid = '{0A6D88FC-E633-424A-A09C-62F5877BF90D}';
    function read(views: string) {
        return parseWorkbookPart(
            makePart(
                '/xl/book.xml',
                `<workbook xmlns="${SPREADSHEET_STRICT_NS}"
                    xmlns:v="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
                    xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
                    xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3">
                    <bookViews>${views}</bookViews>
                </workbook>`,
            ),
        ).bookViews;
    }

    it('仅按 xr2 命名空间读取，逐项保留声明和省略', () => {
        const views = read(`
            <workbookView v:uid="&#x9;${uid} " xr:uid="other"/>
            <workbookView uid="other" xr:uid="other" xr3:uid="other"/>
            <workbookView/>
            <workbookView v:uid="${uid}"/>`);
        expect(views.map((view) => view.uid)).toEqual([uid, undefined, undefined, uid]);
    });

    it.each(['', uid.toLowerCase(), uid.slice(1, -1), `\u00a0${uid}`])(
        '拒绝后续视图中的非法标识 %#',
        (invalid) => {
            expect(() => read(`<workbookView/><workbookView v:uid="${invalid}"/>`)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/book.xml' }),
            );
        },
    );
});

describe.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])('工作簿声明 %s', (ns) => {
    const sheets = '<sheets><sheet name="A" sheetId="1" r:id="a"/></sheets>';
    const parse = (body: string, attrs = '') =>
        parseWorkbookPart(
            makePart(
                '/xl/book.xml',
                `<workbook xmlns="${ns}" xmlns:r="${ns === SPREADSHEET_NS ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS}" ${attrs}>${body}</workbook>`,
            ),
        );

    it('不同变体的同名声明只留在 XML 中，不参与分组、恢复设置或区块排序', () => {
        const other = ns === SPREADSHEET_NS ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
        const w = parse(
            `${sheets}<x:fileRecoveryPr/><x:functionGroups/><functionGroups><x:functionGroup name="X"/></functionGroups><x:oleSize ref="A1"/>`,
            `xmlns:x="${other}"`,
        );
        expect(w.functionGroups?.items).toEqual([]);
        expect(w.fileRecoveryPr).toEqual([]);
        expect(w.oleSize).toBeUndefined();
        expect(w.xmlDocument().findFirst('oleSize')).toBeDefined();
    });

    it('保留文件声明的符合性类别、函数分组、原始嵌入范围和多条恢复设置', () => {
        const w = parse(
            `${sheets}<functionGroups builtInGroupCount=" +0256 ">
        <functionGroup name="A_x0020_B"/><functionGroup/><functionGroup name=""/><functionGroup name="A_x0020_B"/>
        </functionGroups><calcPr/><oleSize ref="b2:C7"/>
        <fileRecoveryPr autoRecover="0" crashSave="true" dataExtractLoad=" 1 " repairLoad="false"/>
        <fileRecoveryPr/><extLst/>`,
            'conformance="strict"',
        );
        expect(w.conformance).toBe('strict');
        expect(w.functionGroups).toStrictEqual({
            builtInGroupCount: 256,
            items: [{ name: 'A B' }, { name: undefined }, { name: '' }, { name: 'A B' }],
        });
        expect(w.oleSize).toEqual({ ref: 'b2:C7' });
        expect(w.fileRecoveryPr).toStrictEqual([
            { autoRecover: false, crashSave: true, dataExtractLoad: true, repairLoad: false },
            {
                autoRecover: undefined,
                crashSave: undefined,
                dataExtractLoad: undefined,
                repairLoad: undefined,
            },
        ]);
    });
    it('区别省略、显式空集合和显式默认值，不按命名空间推断符合性', () => {
        const empty = parse(sheets);
        expect(empty.conformance).toBeUndefined();
        expect(empty.oleSize).toBeUndefined();
        expect(empty.functionGroups).toBeUndefined();
        expect(empty.fileRecoveryPr).toEqual([]);
        const w = parse(
            `${sheets}<functionGroups/><oleSize ref="XFD1048576"/>`,
            'conformance="transitional"',
        );
        expect(w.conformance).toBe('transitional');
        expect(w.oleSize?.ref).toBe('XFD1048576');
        expect(w.functionGroups).toStrictEqual({ builtInGroupCount: undefined, items: [] });
        expect(
            parse(`${sheets}<functionGroups builtInGroupCount="16"/>`).functionGroups
                ?.builtInGroupCount,
        ).toBe(16);
    });
    it('忽略外部同名元素及非常规位置的兼容分支，保留 XML', () => {
        const alt =
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:v"><mc:Choice Requires="v"><functionGroup name="X"/></mc:Choice></mc:AlternateContent>';
        const w = parse(
            `${sheets}<functionGroups>${alt}<functionGroup>${alt}</functionGroup></functionGroups><oleSize ref="A1">${alt}</oleSize><fileRecoveryPr>${alt}</fileRecoveryPr><v:fileRecoveryPr xmlns:v="urn:v"/>`,
        );
        expect(w.functionGroups?.items).toHaveLength(1);
        expect(w.fileRecoveryPr).toHaveLength(1);
        expect(w.xmlDocument().findFirst('AlternateContent')).toBeDefined();
    });
    const err = expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/book.xml' });
    it.each(['Strict', ' transitional', '', 'extended'])('拒绝未知的符合性声明 %s', (v) => {
        expect(() => parse(sheets, `conformance="${v}"`)).toThrowError(err);
    });
    it.each([
        '<functionGroups/><functionGroups/>',
        '<functionGroups builtInGroupCount="-1"/>',
        '<functionGroups builtInGroupCount="4294967296"/>',
        '<functionGroups builtInGroupCount="1&#xA0;"/>',
        '<functionGroups><x/></functionGroups>',
        '<functionGroups><functionGroup><x/></functionGroup></functionGroups>',
        '<oleSize ref="A1"/><oleSize ref="B2"/>',
        '<oleSize ref="A1"><x/></oleSize>',
        '<calcPr/><functionGroups/>',
        '<oleSize ref="A1"/><calcPr/>',
        '<fileRecoveryPr/><oleSize ref="A1"/>',
        '<fileRecoveryPr/><webPublishing/>',
        '<extLst/><fileRecoveryPr/>',
        '<fileRecoveryPr autoRecover="on"/>',
        '<fileRecoveryPr crashSave="2"/>',
        '<fileRecoveryPr dataExtractLoad="1&#xA0;"/>',
        '<fileRecoveryPr repairLoad=""/>',
        '<fileRecoveryPr><x/></fileRecoveryPr>',
    ])('拒绝无效声明 %s', (body) => expect(() => parse(sheets + body)).toThrowError(err));
    it.each(['<functionGroups/>', '<oleSize ref="A1"/>', '<fileRecoveryPr/>'])(
        '拒绝 sheets 之前的 %s',
        (before) => expect(() => parse(before + sheets)).toThrowError(err),
    );
    it.each([
        '<oleSize/>',
        '<oleSize ref=""/>',
        '<oleSize ref="A2:A1"/>',
        '<oleSize ref="B0"/>',
        '<oleSize ref="A1 B2"/>',
    ])('拒绝无效嵌入区域 %s', (node) => {
        expect(() => parse(sheets + node)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF', path: '/xl/book.xml' }),
        );
    });
});
