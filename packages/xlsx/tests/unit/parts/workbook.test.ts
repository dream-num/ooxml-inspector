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
