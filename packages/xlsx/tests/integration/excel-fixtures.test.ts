import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseFormula, shiftFormula } from '@ooxml-inspector/formula';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { assert, describe, expect, it } from 'vitest';

import { drawingTextBodyToPlainText, openWorkbook } from '../../src/index.js';
import { directAnchor } from '../drawing-anchor.js';

const fixturesDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../fixtures');

function loadFixture(name: string): Uint8Array {
    return fs.readFileSync(path.join(fixturesDir, name));
}

describe('integration: XLSX fixtures', () => {
    it('读取并偏移 Excel 原生 Unicode 跨表和三维公式', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/unicode-sheet-names.xlsx'));
        const sheet = wb.worksheetAt(0);
        for (const [address, source, shifted] of [
            ['A2', '金额💰!A1', '金额💰!B2'],
            ['B2', 'SUM(金额💰!$A1:A$1)', 'SUM(金额💰!$A2:B$1)'],
            ['C2', 'SUM(金额💰:End_!A1)', 'SUM(金额💰:End_!B2)'],
            ['D2', 'SUM(Start_:金额💰!A1)', 'SUM(Start_:金额💰!B2)'],
            ['E1', 'SUM(①:金额💰!A1)', 'SUM(①:金额💰!B2)'],
        ] as const) {
            const text = sheet?.cell(address).formula()?.text;
            expect(text).toBe(source);
            assert.isDefined(text);
            expect(parseFormula(text).range).toEqual({ start: 0, end: text.length });
            expect(shiftFormula(text, 1, 1)).toBe(shifted);
        }
    });

    function workbookCopy() {
        const files = unzipSync(loadFixture('excel-native/worksheet/x14-data-bars.xlsx'));
        const key = 'xl/workbook.xml';
        const bytes = files[key];
        if (!bytes) throw new Error('缺少工作簿');
        const open = (raw: string) => openWorkbook(zipSync({ ...files, [key]: strToU8(raw) }));
        return { original: strFromU8(bytes), open };
    }

    it('打开工作簿时读取分组、嵌入范围与恢复声明，损坏的声明在打开时报错', () => {
        const { original, open } = workbookCopy();
        const xml = original
            .replace('<workbook ', '<workbook conformance="transitional" ')
            .replace(
                '</sheets>',
                '</sheets><functionGroups><functionGroup name="Group"/></functionGroups>',
            )
            .replace('<extLst>', '<oleSize ref="A1:C3"/><fileRecoveryPr crashSave="1"/><extLst>');
        const model = open(xml).parts.workbook;
        expect(model).toMatchObject({
            conformance: 'transitional',
            functionGroups: { items: [{ name: 'Group' }] },
            oleSize: { ref: 'A1:C3' },
            fileRecoveryPr: [{ crashSave: true }],
        });
        expect(() => open(xml.replace('crashSave="1"', 'crashSave="bad"'))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/workbook.xml' }),
        );
        expect(() => open(xml.replace('A1:C3', 'C3:A1'))).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF', path: '/xl/workbook.xml' }),
        );
    });

    it('打开带小数 tabRatio 的副本并聚合工作簿诊断', () => {
        const { original, open } = workbookCopy();
        const rawValue = '937.1446608776012';
        const wb = open(
            original.replace('<workbookView ', `<workbookView tabRatio="${rawValue}" `),
        );
        expect(wb.parts.workbook.bookViews[0]?.tabRatio).toBeUndefined();
        expect(wb.diagnostics()).toMatchObject([
            {
                code: 'INVALID_VALUE',
                path: '/xl/workbook.xml',
                element: 'workbookView',
                attribute: 'tabRatio',
                rawValue,
            },
        ]);
        expect(wb.diagnostics()).toEqual(wb.parts.workbook.diagnostics);
    });

    it('工作簿使用默认页签，按读取顺序聚合非标准页签和工作表首页码诊断', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/rows-and-columns.xlsx'));
        const book = 'xl/workbook.xml';
        const sheet = 'xl/worksheets/sheet1.xml';
        const bookXml = files[book];
        const sheetXml = files[sheet];
        assert.isDefined(bookXml);
        assert.isDefined(sheetXml);
        files[book] = strToU8(
            strFromU8(bookXml)
                .replace('<workbookView ', '<workbookView activeTab="-1" ')
                .replace('name="DefaultSheet"', 'name="DefaultSheet" state="show"'),
        );
        files[sheet] = strToU8(
            strFromU8(sheetXml).replace(
                '</worksheet>',
                '<pageSetup firstPageNumber="-1" useFirstPageNumber="0"/></worksheet>',
            ),
        );
        const wb = openWorkbook(zipSync(files));
        expect(wb.diagnostics()).toHaveLength(2);
        expect(wb.tabs[0]?.state).toBe('visible');
        expect(wb.activeSheet()?.name).toBe('DefaultSheet');
        expect(wb.worksheetAt(0)?.parts.worksheet.pageSetup).toMatchObject({
            firstPageNumber: undefined,
            useFirstPageNumber: false,
        });
        expect(wb.diagnostics()).toMatchObject([
            { path: '/xl/workbook.xml', attribute: 'activeTab', rawValue: '-1' },
            { path: '/xl/workbook.xml', attribute: 'state', rawValue: 'show' },
            { path: '/xl/worksheets/sheet1.xml', attribute: 'firstPageNumber', rawValue: '-1' },
        ]);
    });

    it('读取 Excel 重存的重连方式 4', () => {
        const wb = openWorkbook(loadFixture('excel-resaved/workbook/connection-reconnect.xlsx'));
        expect(wb.parts.connections()?.connections[0]?.reconnectionMethod).toBe(4);
    });

    it('原生文本导入样张的副本可并列检查数据库、OLAP 和 Web 查询声明', () => {
        const files = unzipSync(loadFixture('excel-native/workbook/connection-delimited.xlsx'));
        const path = 'xl/connections.xml';
        const xml = files[path];
        assert.isDefined(xml);
        const declarations = `
        <connection id="2" type="5" refreshedVersion="8">
          <dbPr connection="Data Source=sample" command="Cube" commandType="1"/>
          <olapPr sendLocale="1" rowDrillCount="1000"/>
        </connection>
        <connection id="3" type="4" refreshedVersion="8">
          <webPr url="https://example.invalid/" htmlTables="1">
            <tables count="3"><s v="Sales"/><m/><x v="2"/></tables>
          </webPr>
          <parameters><parameter parameterType="cell" cell="Sheet1!$C$1"/></parameters>
        </connection>`;
        files[path] = strToU8(
            strFromU8(xml).replace('</connections>', `${declarations}</connections>`),
        );
        const wb = openWorkbook(zipSync(files));
        const part = wb.parts.connections();
        expect(wb.parts.connections()).toBe(part);
        expect(part?.connections).toMatchObject([
            {
                id: 1,
                textPr: { firstRow: 2 },
                dbPr: undefined,
                olapPr: undefined,
                webPr: undefined,
                parameters: undefined,
            },
            {
                id: 2,
                dbPr: { commandType: 1, command: 'Cube' },
                olapPr: { sendLocale: true, rowDrillCount: 1000 },
            },
            {
                id: 3,
                webPr: {
                    tables: {
                        count: 3,
                        items: [{ type: 's', v: 'Sales' }, { type: 'm' }, { type: 'x', v: 2 }],
                    },
                },
                parameters: {
                    count: undefined,
                    items: [{ parameterType: 'cell', cell: 'Sheet1!$C$1' }],
                },
            },
        ]);
    });

    it('文本导入副本分别保留编码声明与查询刷新开关，未绑定前缀仍拒绝', () => {
        const files = unzipSync(loadFixture('excel-native/workbook/connection-delimited.xlsx'));
        const connection = 'xl/connections.xml';
        const query = 'xl/queryTables/queryTable1.xml';
        const connXml = files[connection];
        const queryXml = files[query];
        assert.isDefined(connXml);
        assert.isDefined(queryXml);
        files[connection] = strToU8(
            strFromU8(connXml).replace(
                '<textPr ',
                '<textPr fileType="mac" characterSet="UTF-8" delimiter="||" ',
            ),
        );
        files[query] = strToU8(
            strFromU8(queryXml).replace('<queryTable ', '<queryTable firstBackgroundRefresh="1" '),
        );
        const wb = openWorkbook(zipSync(files));
        expect(wb.parts.connections()?.connections[0]?.textPr).toMatchObject({
            fileType: 'mac',
            characterSet: 'UTF-8',
            delimiter: '||',
        });
        expect(wb.worksheetAt(0)?.parts.queryTables()[0]).toMatchObject({
            backgroundRefresh: false,
            firstBackgroundRefresh: true,
        });
        expect(wb.diagnostics()).toEqual([]);
        files[connection] = strToU8(
            strFromU8(connXml).replace('<textPr ', '<textPr other:delimiter="|" '),
        );
        expect(() => openWorkbook(zipSync(files)).parts.connections()).toThrowError(
            expect.objectContaining({ code: 'MALFORMED_XML' }),
        );
    });

    it('读取 Excel 文本连接，保留定宽模式下同时声明的逗号开关', () => {
        const read = (kind: string) =>
            openWorkbook(
                loadFixture(`excel-native/workbook/connection-${kind}.xlsx`),
            ).parts.connections()?.connections;
        expect(read('delimited')).toMatchObject([
            {
                id: 1,
                name: 'regions',
                type: 6,
                refreshedVersion: 8,
                saveData: true,
                uid: '{9677CD70-53F0-5F4E-8304-4FBA84B93A77}',
                textPr: {
                    sourceFile: '/fixture/regions.txt',
                    firstRow: 2,
                    prompt: false,
                    tab: false,
                    semicolon: true,
                    consecutive: true,
                    delimited: undefined,
                    textFields: { count: 2, fields: [{ type: 'text' }, { type: undefined }] },
                },
            },
        ]);
        expect(read('fixed-width')).toMatchObject([
            {
                textPr: {
                    delimited: false,
                    comma: true,
                    firstRow: undefined,
                    textFields: {
                        count: 3,
                        fields: [
                            { type: 'text', position: undefined },
                            { type: 'skip', position: 4 },
                            { type: undefined, position: 7 },
                        ],
                    },
                },
            },
        ]);
    });

    it('分别读取 Excel 数据条的标准声明与同一 GUID 对应的 x14 补充信息', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/x14-data-bars.xlsx'));
        const ws = wb.worksheet('Bars');
        const sheet = ws?.parts.worksheet;
        const ext = sheet?.extLst[0];
        if (ext?.type !== 'conditionalFormattings')
            throw new Error('missing conditionalFormattings');
        expect(ext.uri).toBe('{78C0D931-6437-407d-A8EE-F0AAD7539E65}');
        const [a, b] = sheet?.conditionalFormattings ?? [];
        expect(a?.cfRules[0]?.extLst.find((e) => e.type === 'cfRuleId')?.id).toBe(
            '{88197860-81A2-B143-84EB-7D72F25B6B41}',
        );
        expect(b?.cfRules[0]?.extLst.find((e) => e.type === 'cfRuleId')?.id).toBe(
            '{C81DB848-EC68-9B47-8A58-3850BE3C43C4}',
        );
        expect(b?.cfRules[0]).toMatchObject({
            priority: 2,
            dataBar: { showValue: false, color: { rgb: 'FF638EC6' } },
        });
        const blocks = ws?.conditionalFormattings();
        expect(blocks?.map((block) => block.source)).toEqual(['standard', 'standard']);
        expect(ws?.cell('B1').conditionalFormattings()).toHaveLength(1);
        expect(ws?.cell('B1').conditionalFormattings()[0]).toBe(blocks?.[1]);
        const rule = blocks?.[1]?.rules[0];
        if (rule?.source !== 'standard') throw new Error('缺少标准数据条');
        expect(rule.partModel).toBe(b?.cfRules[0]);
        expect(rule.x14Extension).toBe(ext.conditionalFormattings[1]?.cfRules[0]);
        expect(rule.x14Extension?.dataBar?.gradient).toBe(false);
        expect(ext.conditionalFormattings).toMatchObject([
            {
                sqref: { text: 'A1:A4' },
                cfRules: [
                    {
                        type: 'dataBar',
                        priority: undefined,
                        id: a?.cfRules[0]?.extLst.find((e) => e.type === 'cfRuleId')?.id,
                        dataBar: {
                            axisPosition: 'none',
                            gradient: undefined,
                            minLength: 0,
                            maxLength: 100,
                            negativeBarColorSameAsPositive: true,
                        },
                    },
                ],
            },
            {
                sqref: { text: 'B1:B4' },
                cfRules: [
                    {
                        type: 'dataBar',
                        priority: undefined,
                        id: b?.cfRules[0]?.extLst.find((e) => e.type === 'cfRuleId')?.id,
                        dataBar: {
                            border: true,
                            gradient: false,
                            showValue: undefined,
                            cfvos: [{ type: 'min' }, { type: 'max' }],
                            axisPosition: 'middle',
                            fillColor: undefined,
                            borderColor: { rgb: 'FF000000' },
                            axisColor: { rgb: 'FF000000' },
                        },
                    },
                ],
            },
        ]);
    });

    it('样张副本中带 priority 的 x14 数据条独立列出，即使 GUID 与标准规则相同', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/x14-data-bars.xlsx'));
        const key = 'xl/worksheets/sheet1.xml';
        const sheet = files[key];
        if (!sheet) throw new Error('缺少数据条工作表');
        files[key] = strToU8(
            strFromU8(sheet)
                .replace('<x14:cfRule ', '<x14:cfRule priority="3" ')
                .replace('</x14:dataBar>', '<x14:fillColor rgb="FF638EC6"/></x14:dataBar>'),
        );
        const ws = openWorkbook(zipSync(files)).worksheet('Bars');
        const blocks = ws?.conditionalFormattings();
        expect(blocks?.map((b) => b.source)).toEqual(['standard', 'standard', 'x14']);
        const hits = ws?.cell('A1').conditionalFormattings();
        expect(hits?.[0]?.rules[0]).toMatchObject({ source: 'standard', x14Extension: undefined });
        expect(hits?.[1]).toBe(blocks?.[2]);
        expect(hits?.[1]?.rules[0]).toMatchObject({
            source: 'x14',
            priority: 3,
            partModel: { dataBar: { fillColor: { rgb: 'FF638EC6' } } },
        });
    });

    it('透视缓存的外部关系缺少 Id 和 Target 时仍可打开工作簿并检查原始声明', () => {
        const files = unzipSync(loadFixture('excel-native/workbook/pivot-cache-references.xlsx'));
        const key = 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels';
        files[key] =
            strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" TargetMode="External"/>
        </Relationships>`);
        const book = files['xl/workbook.xml'];
        assert.isDefined(book);
        files['xl/workbook.xml'] = strToU8(
            strFromU8(book).replace('<workbookView ', '<workbookView tabRatio="937.5" '),
        );
        const wb = openWorkbook(zipSync(files));
        const opc = wb.rawPackage.diagnostics();
        expect(opc).toStrictEqual(
            ['Id', 'Target'].map((attribute) => ({
                code: 'MISSING_REQUIRED_ATTRIBUTE',
                path: `/${key}`,
                element: 'Relationship',
                attribute,
                message: expect.stringContaining(attribute),
            })),
        );
        expect(wb.parts.workbook.diagnostics).toMatchObject([{ attribute: 'tabRatio' }]);
        const expected = [...opc, ...wb.parts.workbook.diagnostics];
        expect(wb.diagnostics()).toEqual(expected);
        const rels = wb.parts.pivotCacheDefinition(0)?.rawPart.relationshipsPart();
        expect(rels?.relationships).toEqual([]);
        expect(rels?.diagnostics).toEqual(opc);
        expect(rels?.xmlDocument().root.child('Relationship')?.attr('TargetMode')).toBe('External');
        expect(wb.worksheetAt(0)?.name).toBe('Sales');
        expect(wb.diagnostics()).toEqual(expected);
    });

    it('沿工作簿关系定位 Excel 三张透视表使用的两份缓存定义', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/pivot-cache-references.xlsx'));
        const book = wb.parts.workbook;
        expect(book.pivotCaches).toEqual([
            { cacheId: 0, rId: 'rId2' },
            { cacheId: 4, rId: 'rId3' },
        ]);
        const paths = book.pivotCaches.map((ref) => book.rawPart.resolveRel(ref.rId)?.path);
        expect(paths).toEqual([
            '/xl/pivotCache/pivotCacheDefinition1.xml',
            '/xl/pivotCache/pivotCacheDefinition2.xml',
        ]);
        const caches = wb.parts.pivotCacheDefinitions();
        expect(caches.map((cache) => cache.path)).toEqual(paths);
        for (const cache of caches) {
            expect(cache.cacheHierarchies).toBeUndefined();
            expect(cache.kpis).toBeUndefined();
            expect(cache.dimensions).toBeUndefined();
            expect(cache.measureGroups).toBeUndefined();
            expect(cache.maps).toBeUndefined();
        }
        const sales = wb.worksheet('Sales');
        const tableTargets = ['rId1', 'rId2', 'rId3'].map(
            (id) => sales?.parts.worksheet.rawPart.resolveRel(id)?.resolveRel('rId1')?.path,
        );
        expect(tableTargets).toEqual([paths[1], paths[0], paths[0]]);
        expect(sales?.cell('B13').value).toBe(26);
        expect(sales?.cell('J12').value).toBe(11);
    });

    it('直接按透视缓存的绝对来源地址查询，保留来源声明', () => {
        const files = unzipSync(loadFixture('excel-native/workbook/pivot-cache-references.xlsx'));
        const key = 'xl/pivotCache/pivotCacheDefinition1.xml';
        const xml = files[key];
        assert.isDefined(xml);
        files[key] = strToU8(strFromU8(xml).replace('ref="A1:C5"', 'ref="$A$1:$C$5"'));
        const wb = openWorkbook(zipSync(files));
        const cache = wb.parts.pivotCacheDefinition(0);
        const source = cache?.cacheSource.worksheetSource;
        assert.isDefined(source);
        assert.isDefined(source.sheet);
        assert.isDefined(source.ref);
        const ws = wb.worksheet(source.sheet);
        assert.isDefined(ws);

        const range = ws.range(source.ref);
        const refs = [...range.iterCells()].map((cell) => cell.ref);
        expect(range.ref).toBe('A1:C5');
        expect(refs).toHaveLength(15);
        expect(refs).toEqual([...ws.range(1, 1, 5, 3).iterCells()].map((cell) => cell.ref));
        expect(cache?.cacheSource.worksheetSource?.ref).toBe('$A$1:$C$5');
        expect(cache?.diagnostics).toEqual([]);
    });

    function withValidationTitle(title: string) {
        const files = unzipSync(loadFixture('excel-native/worksheet/cross-sheet-validation.xlsx'));
        const path = 'xl/worksheets/sheet2.xml';
        const xml = files[path];
        if (!xml) throw new Error(path);
        files[path] = strToU8(
            strFromU8(xml).replace('promptTitle="Choose"', `promptTitle="${title}"`),
        );
        return openWorkbook(zipSync(files));
    }

    it('拒绝触发 Excel 修复提示的 256 个 UTF-16 代码单元的 x14 验证标题', () => {
        const wb = withValidationTitle(`${'A'.repeat(254)}😀`);
        expect(() => wb.worksheet('Entry')).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet2.xml',
            }),
        );
    });

    it('读取超过正文长度限制的 x14 验证标题，仍可访问同表单元格', () => {
        const title = 'A'.repeat(33);
        const wb = withValidationTitle(title);
        const ws = wb.worksheet('Entry');
        expect(ws?.parts.worksheet.extLst[0]).toMatchObject({
            type: 'dataValidations',
            dataValidations: [expect.objectContaining({ promptTitle: title }), expect.anything()],
        });
        expect(ws?.cell('B1').value).toBe('Remote');
        expect(wb.diagnostics()).toEqual([]);
    });

    it('标准数据验证和 x14 跨表数据验证分别保留', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/cross-sheet-validation.xlsx'));
        const ws = wb.worksheet('Entry');
        const sheet = ws?.parts.worksheet;
        expect(sheet?.dataValidations?.count).toBe(1);
        expect(sheet?.dataValidations?.dataValidations).toMatchObject([
            {
                type: 'list',
                sqref: 'A2:A4',
                formula1: '"Yes,No"',
                uid: '{0F3CD741-B0D6-F042-B977-F4A440753BCF}',
            },
        ]);
        expect(sheet?.extLst).toMatchObject([
            {
                type: 'dataValidations',
                uri: '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}',
                count: 2,
                dataValidations: [
                    {
                        type: 'list',
                        sqref: { text: 'B2:B4', edited: undefined },
                        uid: '{461EF938-C87C-B24B-9ADE-A02A264892AA}',
                        allowBlank: true,
                        promptTitle: 'Choose',
                        prompt: 'Pick a color',
                        formula1: { f: "'Source Data'!$A$1:$A$3" },
                        formula2: undefined,
                    },
                    {
                        type: 'whole',
                        sqref: { text: 'C2:C4', edited: undefined },
                        operator: undefined,
                        formula1: { f: "'Source Data'!$B$1" },
                        formula2: { f: "'Source Data'!$B$2" },
                    },
                ],
            },
        ]);
        const rules = ws?.dataValidations();
        expect(rules).toMatchObject([
            { source: 'standard', sqref: 'A2:A4', formula1: '"Yes,No"' },
            {
                source: 'x14',
                type: 'list',
                sqref: 'B2:B4',
                formula1: "'Source Data'!$A$1:$A$3",
                prompt: 'Pick a color',
            },
            {
                source: 'x14',
                type: 'whole',
                sqref: 'C2:C4',
                operator: 'between',
                formula1: "'Source Data'!$B$1",
                formula2: "'Source Data'!$B$2",
            },
        ]);
        const ext = sheet?.extLst[0];
        if (ext?.type !== 'dataValidations') throw new Error('缺少数据验证扩展');
        expect(ws?.cell('B2').dataValidations()[0]?.partModel).toBe(ext.dataValidations[0]);
        expect(ws?.cell('C4').dataValidations()[0]).toBe(rules?.[2]);
        expect(sheet?.xmlDocument().findFirst('extLst')?.rawStr()).toContain(
            '<xm:sqref>B2:B4</xm:sqref>',
        );
    });

    it('跨表列表目标改为 #REF! 后保留声明，单元格仍能命中其他规则', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/cross-sheet-validation.xlsx'));
        const part = 'xl/worksheets/sheet2.xml';
        const xml = files[part];
        if (!xml) throw new Error(part);
        files[part] = strToU8(
            strFromU8(xml).replace('<xm:sqref>B2:B4</xm:sqref>', '<xm:sqref>#REF!</xm:sqref>'),
        );
        const wb = openWorkbook(zipSync(files));
        const ws = wb.worksheet('Entry');
        const ext = ws?.parts.worksheet.extLst[0];
        if (ext?.type !== 'dataValidations') throw new Error('缺少数据验证扩展');
        expect(ext.count).toBe(2);
        expect(ext.dataValidations[0]?.sqref.text).toBe('#REF!');
        const rules = ws?.dataValidations();
        expect(rules).toMatchObject([
            { source: 'standard', sqref: 'A2:A4' },
            { source: 'x14', sqref: '#REF!', ranges: [], formula1: "'Source Data'!$A$1:$A$3" },
            { source: 'x14', sqref: 'C2:C4' },
        ]);
        expect(rules?.[1]?.partModel).toBe(ext.dataValidations[0]);
        expect(ws?.cell('A2').dataValidations()[0]).toBe(rules?.[0]);
        expect(ws?.cell('B2').dataValidations()).toEqual([]);
        expect(ws?.cell('C2').dataValidations()[0]).toBe(rules?.[2]);
        expect(wb.diagnostics()).toEqual([]);
    });

    it('在跨表样张副本中将 x14 列表改为非连续区域，保留标准规则', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/cross-sheet-validation.xlsx'));
        const part = 'xl/worksheets/sheet2.xml';
        const xml = files[part];
        if (!xml) throw new Error(part);
        files[part] = strToU8(
            strFromU8(xml).replace('<xm:sqref>B2:B4</xm:sqref>', '<xm:sqref>B2 B4</xm:sqref>'),
        );
        const ws = openWorkbook(zipSync(files)).worksheet('Entry');
        const rule = ws?.cell('B2').dataValidations()[0];
        expect(rule?.ranges.map((r) => r.ref)).toEqual(['B2', 'B4']);
        expect(ws?.cell('B3').dataValidations()).toEqual([]);
        expect(ws?.cell('B4').dataValidations()[0]).toBe(rule);
        expect(ws?.cell('A3').dataValidations()[0]?.source).toBe('standard');
    });

    it('跨表整数验证仅声明 formula2 时保留位置，未绑定前缀仍拒读', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/cross-sheet-validation.xlsx'));
        const part = 'xl/worksheets/sheet2.xml';
        const xml = files[part];
        if (!xml) throw new Error(part);
        const modified = strFromU8(xml).replace(
            "<x14:formula1><xm:f>'Source Data'!$B$1</xm:f></x14:formula1>",
            '',
        );
        files[part] = strToU8(modified);
        const wb = openWorkbook(zipSync(files));
        expect(wb.worksheet('Entry')?.cell('C2').dataValidations()[0]).toMatchObject({
            type: 'whole',
            operator: 'between',
            formula1: undefined,
            formula2: "'Source Data'!$B$2",
            partModel: {
                operator: undefined,
                formula1: undefined,
                formula2: { f: "'Source Data'!$B$2" },
            },
        });
        expect(wb.diagnostics()).toEqual([]);

        files[part] = strToU8(modified.replaceAll('x14:formula2', 'unbound:formula2'));
        expect(() => openWorkbook(zipSync(files)).worksheet('Entry')?.parts.worksheet).toThrowError(
            /unbound/i,
        );
    });

    it('编辑 A3 的提示后，A2 和 A4 仍命中同一条标准数据验证', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/split-validation.xlsx'));
        const ws = wb.worksheet('Entry');
        const group = ws?.parts.worksheet.dataValidations;
        expect(group).toMatchObject({
            count: 2,
            dataValidations: [
                {
                    sqref: 'A2 A4',
                    uid: '{0F3CD741-B0D6-F042-B977-F4A440753BCF}',
                    promptTitle: undefined,
                },
                {
                    sqref: 'A3',
                    uid: '{21520FE8-F782-A44B-B91C-AAD5536A0FC7}',
                    promptTitle: 'Choice',
                },
            ],
        });
        expect(ws?.cell('A2').dataValidations()[0]?.partModel).toBe(group?.dataValidations[0]);
        expect(ws?.cell('A4').dataValidations()[0]?.partModel).toBe(group?.dataValidations[0]);
        expect(ws?.cell('A3').dataValidations()[0]?.partModel).toBe(group?.dataValidations[1]);
    });

    it('跨表列表改为固定列表后，标准规则保留标识，x14 仅剩整数规则', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/validation-local-list.xlsx'));
        const ws = wb.worksheet('Entry');
        expect(ws?.parts.worksheet.dataValidations?.count).toBe(2);
        expect(ws?.cell('B2').dataValidations()).toMatchObject([
            { uid: '{461EF938-C87C-B24B-9ADE-A02A264892AA}', sqref: 'B2:B4', formula1: '"Yes,No"' },
        ]);
        expect(ws?.parts.worksheet.extLst).toMatchObject([
            { type: 'dataValidations', count: 1, dataValidations: [{ sqref: { text: 'C2:C4' } }] },
        ]);
        expect(ws?.cell('C2').dataValidations()).toMatchObject([
            { source: 'x14', type: 'whole', operator: 'between' },
        ]);
    });

    describe('标准列表验证的直接声明与兼容性分支', () => {
        const colors = '"Red,Blue","Gold"';
        const yesNo = '"Yes,No"';
        const list = `<x12ac:list>${colors}</x12ac:list>`;
        const formula = `<formula1>${yesNo}</formula1>`;
        const x12ac = 'http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac';

        function readRule(content: string) {
            const files = unzipSync(
                loadFixture('excel-native/worksheet/validation-local-list.xlsx'),
            );
            const key = 'xl/worksheets/sheet2.xml';
            const bytes = files[key];
            assert.isDefined(bytes);
            files[key] = strToU8(
                strFromU8(bytes)
                    .replace(
                        '<dataValidation ',
                        `<dataValidation xmlns:x12ac="${x12ac}" xmlns:alt="urn:unsupported" `,
                    )
                    .replace(formula, content),
            );
            const ws = openWorkbook(zipSync(files)).worksheet('Entry');
            assert.isDefined(ws);
            const [rule] = ws.cell('A2').dataValidations();
            assert(rule?.source === 'standard');
            expect(rule.sqref).toBe('A2:A4');
            for (const cell of ['B2', 'B3', 'B4']) {
                expect(ws.cell(cell).dataValidations()).toMatchObject([
                    {
                        source: 'standard',
                        sqref: 'B2:B4',
                        list: undefined,
                        formula1: yesNo,
                        partModel: {
                            list: undefined,
                            formula1: yesNo,
                            alternateContent: undefined,
                        },
                    },
                ]);
            }
            return rule;
        }

        const listOnly = { list: colors, formula1: undefined, formula2: undefined };
        const formulaOnly = { list: undefined, formula1: yesNo, formula2: undefined };

        it.each([
            { requires: 'x12ac', uri: x12ac, expected: listOnly },
            { requires: 'alt', uri: 'urn:unsupported', expected: formulaOnly },
        ])(
            '按 Requires="$requires" 选择 A2:A4 的列表来源，保留全部分支',
            ({ requires, uri, expected }) => {
                const rule = readRule(`<mc:AlternateContent>
                <mc:Choice Requires="${requires}">${list}</mc:Choice>
                <mc:Fallback>${formula}</mc:Fallback>
            </mc:AlternateContent>`);
                expect(rule).toMatchObject(expected);
                expect(rule.partModel).toMatchObject({
                    list: undefined,
                    formula1: undefined,
                    formula2: undefined,
                });
                expect(rule.partModel.alternateContent).toStrictEqual({
                    choices: [{ requires, requiresNamespaces: [uri], ...listOnly }],
                    fallback: formulaOnly,
                });
            },
        );

        it.each([
            { content: list, expected: listOnly },
            { content: formula, expected: formulaOnly },
        ])('A2:A4 直接声明 $content 时保留原字段', ({ content, expected }) => {
            const rule = readRule(content);
            expect(rule).toMatchObject(expected);
            expect(rule.partModel).toMatchObject({ ...expected, alternateContent: undefined });
        });
    });

    it('首次读取含非法数据验证标识的工作表时报错', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/cross-sheet-validation.xlsx'));
        const part = 'xl/worksheets/sheet2.xml';
        const xml = files[part];
        if (!xml) throw new Error(part);
        files[part] = strToU8(
            strFromU8(xml).replace('{0F3CD741-B0D6-F042-B977-F4A440753BCF}', 'bad'),
        );
        const wb = openWorkbook(zipSync(files));
        expect(wb.worksheet('Source Data')).toBeDefined();
        expect(() => wb.worksheet('Entry')).toThrow(
            expect.objectContaining({ code: 'INVALID_WORKSHEET', path: `/${part}` }),
        );
    });

    it('迷你图保留非自定义轴的上界，仍拒绝 Excel 提示修复的线宽', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/sparkline-lines.xlsx'));
        const path = 'xl/worksheets/sheet1.xml';
        const xml = files[path];
        if (!xml) throw new Error(path);
        const source = strFromU8(xml);
        function variant(attribute: string) {
            files[path] = strToU8(
                source.replace('<x14:sparklineGroup ', `<x14:sparklineGroup ${attribute} `),
            );
            return openWorkbook(zipSync(files));
        }
        const wb = variant('manualMax="100"');
        expect(wb.worksheet('Trend')?.parts.worksheet.extLst[0]).toMatchObject({
            sparklineGroups: [{ manualMax: 100, maxAxisType: undefined }],
        });
        expect(wb.diagnostics()).toEqual([]);
        expect(
            () => variant('lineWeight="1584.1"').worksheet('Trend')?.parts.worksheet,
        ).toThrowError(expect.objectContaining({ code: 'INVALID_WORKSHEET', path: `/${path}` }));
    });

    it('读取 Excel 原生折线迷你图，保留默认属性的省略与组内顺序', () => {
        const sheet = openWorkbook(
            loadFixture('excel-native/worksheet/sparkline-lines.xlsx'),
        ).worksheet('Trend')?.parts.worksheet;
        expect(sheet?.extLst).toMatchObject([
            {
                type: 'sparklineGroups',
                uri: '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}',
                sparklineGroups: [
                    {
                        uid: '{5D866A57-FA2C-AD42-BD0B-E95386F68E13}',
                        type: undefined,
                        lineWeight: undefined,
                        displayEmptyCellsAs: 'gap',
                        markers: undefined,
                        colorSeries: { rgb: 'FF376092' },
                        colorNegative: { rgb: 'FFD00000' },
                        colorAxis: { rgb: 'FF000000' },
                        f: undefined,
                        sparklines: [
                            { f: 'Trend!A1:D1', sqref: { text: 'E1' } },
                            { f: 'Trend!A2:D2', sqref: { text: 'E2' } },
                        ],
                    },
                ],
            },
        ]);
    });

    it('不同目标的迷你图组可共享 uid，未绑定的标识前缀仍拒绝', () => {
        const files = unzipSync(loadFixture('excel-resaved/worksheet/sparkline-groups.xlsx'));
        const path = 'xl/worksheets/sheet1.xml';
        const xml = files[path];
        if (!xml) throw new Error(path);
        const uid = '{00000000-0003-0000-0000-000002000000}';
        const modified = strFromU8(xml).replace('{00000000-0003-0000-0000-000001000000}', uid);
        files[path] = strToU8(modified);
        const wb = openWorkbook(zipSync(files));
        const ext = wb.worksheet('Report')?.parts.worksheet.extLst[0];
        if (ext?.type !== 'sparklineGroups') throw new Error('缺少迷你图扩展');
        expect(
            ext.sparklineGroups.map((g) => [g.uid, g.sparklines.map((v) => v.sqref.text)]),
        ).toEqual([
            [uid, ['E1', 'E2']],
            [uid, ['F1']],
            ['{00000000-0003-0000-0000-000000000000}', ['G1']],
        ]);
        expect(wb.diagnostics()).toEqual([]);
        files[path] = strToU8(modified.replace('xr2:uid=', 'unbound:uid='));
        expect(
            () => openWorkbook(zipSync(files)).worksheet('Report')?.parts.worksheet,
        ).toThrowError(expect.objectContaining({ code: 'MALFORMED_XML' }));
    });

    it('区分迷你图的组级日期轴、跨表数据源和本表目标', () => {
        const sheet = openWorkbook(
            loadFixture('excel-resaved/worksheet/sparkline-groups.xlsx'),
        ).worksheet('Report')?.parts.worksheet;
        const ext = sheet?.extLst[0];
        if (ext?.type !== 'sparklineGroups') throw new Error('missing sparkline groups');
        expect(ext.sparklineGroups).toMatchObject([
            {
                type: undefined,
                lineWeight: 1.5,
                dateAxis: true,
                displayEmptyCellsAs: 'span',
                markers: true,
                displayHidden: true,
                colorSeries: { rgb: 'FF224466' },
                f: "'Source Data'!A1:D1",
                sparklines: [
                    { f: "'Source Data'!A2:D2", sqref: { text: 'E1' } },
                    { f: "'Source Data'!A3:D3", sqref: { text: 'E2' } },
                ],
            },
            {
                type: 'column',
                minAxisType: 'custom',
                maxAxisType: 'custom',
                manualMin: -5,
                manualMax: 10,
                displayEmptyCellsAs: undefined,
                negative: true,
                displayXAxis: true,
                rightToLeft: true,
                colorSeries: { theme: 4, tint: -0.499984740745262 },
                sparklines: [{ f: 'Report!A1:D1', sqref: { text: 'F1' } }],
            },
            {
                type: 'stacked',
                minAxisType: 'group',
                maxAxisType: 'group',
                high: true,
                low: true,
                first: true,
                last: true,
                displayEmptyCellsAs: 'gap',
                sparklines: [{ f: 'Report!A2:D2', sqref: { text: 'G1' } }],
            },
        ]);
        expect(new Set(ext.sparklineGroups.map((group) => group.uid)).size).toBe(3);
    });

    it('reads sheets-and-chart-tabs.xlsx (sheet states, order, and chartsheet filtering)', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/sheets-and-chart-tabs.xlsx'));

        expect(wb.date1904).toBe(false);
        // Part Model 忠实保留 4 条 <sheet>（含 ChartTab），Facade 仅保留 3 张普通表
        expect(wb.parts.workbook.sheets).toHaveLength(4);
        expect(wb.worksheets().map((s) => [s.name, s.sheetId, s.state])).toEqual([
            ['Summary', 1, 'visible'],
            ['HiddenSheet', 2, 'hidden'],
            ['VeryHiddenSheet', 3, 'veryHidden'],
        ]);

        const summary = wb.worksheet('Summary');
        expect(summary?.cell('A1').value).toBe('Cat');
        expect(summary?.cell('B2').value).toBe(10);
    });

    it('reads shared-strings.xlsx (dedup, whitespace preserve, multiline, and rich text)', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/shared-strings.xlsx'));
        const sheet = wb.worksheetAt(0);

        expect(wb.sharedStrings()).toEqual(['Hello', '  padded  ', 'line1\nline2', 'BoldNormal']);
        expect(wb.parts.sharedStrings()?.si[3]?.r).toHaveLength(2);
        expect(wb.parts.sharedStrings()?.si[3]?.r[0]).toEqual({ rPr: undefined, t: 'Bold' });
        expect(wb.parts.sharedStrings()?.si[3]?.r[1]).toMatchObject({
            t: 'Normal',
            rPr: { sz: 12, color: { theme: 1 }, family: 2, charset: 134, scheme: 'minor' },
        });
        expect(sheet?.cell('A1').value).toBe('Hello');
        expect(sheet?.cell('A2').value).toBe('Hello');
        expect(sheet?.cell('A3').value).toBe('  padded  ');
        expect(sheet?.cell('A4').value).toBe('line1\nline2');
        expect(sheet?.cell('A5').value).toBe('BoldNormal');
        expect(sheet?.cell('A5').richText?.r).toHaveLength(2);
    });

    it('reads cell-values.xlsx (all scalar types, text vs error #DIV/0!, and styled empty cell)', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/cell-values.xlsx'));
        const sheet = wb.worksheetAt(0);

        expect(sheet?.cell('A1')).toMatchObject({ value: 42.5, valueType: 'number' });
        expect(sheet?.cell('B1')).toMatchObject({ value: true, valueType: 'boolean' });
        expect(sheet?.cell('C1')).toMatchObject({ value: false, valueType: 'boolean' });
        expect(sheet?.cell('D1')).toMatchObject({ value: 'Hello', valueType: 'string' });
        expect(sheet?.cell('E1')).toMatchObject({ value: '#DIV/0!', valueType: 'string' });
        expect(sheet?.cell('F1')).toMatchObject({ value: '#DIV/0!', valueType: 'error' });
        expect(sheet?.cell('G1')).toMatchObject({ value: '#N/A', valueType: 'error' });
        expect(sheet?.cell('H1').partModel).toMatchObject({ s: 2, v: undefined });
        expect(sheet?.cell('H1')).toMatchObject({ exists: true, value: null, valueType: 'empty' });
    });

    it.each([
        { sheet: undefined, row: undefined },
        { sheet: 0.25, row: undefined },
        { sheet: 0.25, row: 0.3 },
        { sheet: 0, row: -0.5 },
    ])('读取工作表和第 1 行的 x14ac:dyDescent（$sheet，$row）', ({ sheet, row }) => {
        const files = unzipSync(loadFixture('excel-native/worksheet/cell-values.xlsx'));
        const key = 'xl/worksheets/sheet1.xml';
        const bytes = files[key];
        assert.isDefined(bytes);
        let xml = strFromU8(bytes);
        if (sheet !== undefined) {
            xml = xml.replace('<sheetFormatPr ', `<sheetFormatPr x14ac:dyDescent="${sheet}" `);
        }
        if (row !== undefined) {
            xml = xml.replace('<row r="1"', `<row r="1" x14ac:dyDescent="${row}"`);
        }
        files[key] = strToU8(xml);
        const ws = openWorkbook(zipSync(files)).worksheetAt(0)?.parts.worksheet;
        expect(ws?.sheetFormatPr).toMatchObject({ defaultRowHeight: 16, dyDescent: sheet });
        expect(ws?.rows.get(1)).toMatchObject({ ht: undefined, dyDescent: row });
    });

    it('读取 Excel 的本地文本查询表与已保存的单元格值', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/local-text-query.xlsx'));
        const ws = wb.worksheetAt(0);
        expect(ws?.parts.tables()).toEqual([]);
        expect(ws?.parts.queryTables()).toMatchObject([
            {
                name: 'RegionSales',
                connectionId: 1,
                backgroundRefresh: false,
                refreshOnLoad: undefined,
                autoFormatId: 0,
                applyFontFormats: true,
                applyNumberFormats: false,
                queryTableRefresh: undefined,
            },
        ]);
        expect(ws?.cell('H3').value).toBe(57);
    });

    it('表格引用顺序独立于关系文件中的顺序，重复引用复用同一查询表', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/local-text-query.xlsx'));
        const sheetPath = 'xl/worksheets/sheet1.xml';
        const queryPath = 'xl/queryTables/queryTable1.xml';
        const data = files[sheetPath];
        const query = files[queryPath];
        if (!data || !query) throw new Error('Missing query table fixture parts');
        const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
        const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
        const rels = (items: string) =>
            strToU8(
                `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`,
            );
        files[sheetPath] = strToU8(
            strFromU8(data).replace(
                '</worksheet>',
                '<tableParts count="3"><tablePart r:id="b"/><tablePart r:id="a"/><tablePart r:id="b"/></tableParts></worksheet>',
            ),
        );
        files['xl/worksheets/_rels/sheet1.xml.rels'] = rels(
            `<Relationship Id="a" Type="${rel}/table" Target="../tables/a.xml"/><Relationship Id="b" Type="${rel}/table" Target="../tables/b.xml"/>`,
        );
        for (const [id, key, ref] of [
            [1, 'a', 'G1:H3'],
            [2, 'b', 'J1:K3'],
        ] as const) {
            files[`xl/tables/${key}.xml`] = strToU8(
                `<table xmlns="${ns}" id="${id}" name="Table${id}" displayName="Table${id}" ref="${ref}" tableType="queryTable" connectionId="1"><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Sales"/></tableColumns></table>`,
            );
            files[`xl/tables/_rels/${key}.xml.rels`] = rels(
                `<Relationship Id="q" Type="${rel}/queryTable" Target="../queryTables/queryTable${id}.xml"/>`,
            );
        }
        files['xl/queryTables/queryTable2.xml'] = strToU8(
            strFromU8(query).replace('RegionSales', 'Other'),
        );
        const wb = openWorkbook(zipSync(files));
        const ws = wb.worksheetAt(0);
        const items = ws?.parts.queryTables();
        expect(items?.map((item) => item.name)).toEqual(['Other', 'RegionSales', 'Other']);
        expect(items?.[0]).toBe(items?.[2]);
        expect(ws?.parts.tables().map((t) => t.name)).toEqual(['Table2', 'Table1', 'Table2']);
        const tables = wb.tables();
        expect(tables.map((t) => t.name)).toEqual(['Table2', 'Table1', 'Table2']);
        expect(tables[0]).toBe(tables[2]);
        expect(tables[0]?.queryTable()).toBe(items?.[0]);
        expect(tables[1]?.queryTable()).toBe(items?.[1]);
        expect(tables[1]?.tableType).toBe('queryTable');
        expect(tables[1]?.connection()?.id).toBe(1);
        expect(tables[1]?.connection()).toBe(wb.parts.connections()?.connections[0]);
    });

    it('工作表声明加载时重算，读取时仍保留原生样张的旧缓存', () => {
        const bytes = loadFixture('excel-native/worksheet/stale-formula-cache.xlsx');
        const original = openWorkbook(bytes).worksheetAt(0);
        expect(original?.parts.worksheet.sheetCalcPr).toBeUndefined();
        expect(original?.cell('A1').value).toBe(11);
        expect(original?.cell('B1').value).toBe(100);

        const files = unzipSync(bytes);
        const key = 'xl/worksheets/sheet1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(
            xml.replace('</sheetData>', '</sheetData><sheetCalcPr fullCalcOnLoad="1"/>'),
        );
        const wb = openWorkbook(zipSync(files));
        const ws = wb.worksheetAt(0);
        expect(wb.parts.workbook.calcPr?.fullCalcOnLoad).toBeUndefined();
        expect(ws?.parts.worksheet.sheetCalcPr?.fullCalcOnLoad).toBe(true);
        expect(ws?.cell('B1').formula()?.text).toBe('SUM(A1:A4)');
        expect(ws?.cell('B1').partModel?.v).toBe('100');
        expect(['B1', 'C1', 'D1'].map((ref) => ws?.cell(ref).value)).toEqual([100, 20, 11]);
    });

    it('分别保留工作簿与工作表的重算声明，工作表错误延迟到访问该表时报告', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/formulas.xlsx'));
        const book = 'xl/workbook.xml';
        const sheet = 'xl/worksheets/sheet1.xml';
        const workbook = strFromU8(files[book] ?? new Uint8Array());
        const worksheet = strFromU8(files[sheet] ?? new Uint8Array());
        files[book] = strToU8(workbook.replace('<calcPr ', '<calcPr fullCalcOnLoad="1" '));
        function read(value: string) {
            files[sheet] = strToU8(
                worksheet.replace(
                    '</sheetData>',
                    `</sheetData><sheetCalcPr fullCalcOnLoad="${value}"/>`,
                ),
            );
            return openWorkbook(zipSync(files));
        }
        const wb = read('false');
        expect(wb.parts.workbook.calcPr?.fullCalcOnLoad).toBe(true);
        expect(wb.worksheetAt(0)?.parts.worksheet.sheetCalcPr?.fullCalcOnLoad).toBe(false);
        const invalid = read('on');
        expect(() => invalid.worksheetAt(0)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });

    it('读取监视窗口中的公式格与使用范围外的空白格，保持稀疏单元格不变', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/cell-watches.xlsx'));
        const ws = wb.worksheetAt(0);
        expect(ws?.parts.worksheet.cellWatches).toEqual([{ r: 'D1' }, { r: 'B1' }, { r: 'E7' }]);
        expect(ws?.cell('D1').value).toBe(11);
        expect(ws?.cell('B1').value).toBe(100);
        expect(ws?.cell('E7').exists).toBe(false);
        expect(ws?.parts.worksheet.dimension?.ref).toBe('A1:D4');
        expect(ws?.parts.worksheet.rows.has(7)).toBe(false);
    });

    it('首次访问工作表时才拒绝监视项的区域引用', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/cell-watches.xlsx'));
        const path = 'xl/worksheets/sheet1.xml';
        const bytes = files[path];
        if (!bytes) {
            throw new Error(`Missing fixture part ${path}`);
        }
        const xml = strFromU8(bytes).replace('<cellWatch r="D1"', '<cellWatch r="D1:D2"');
        files[path] = strToU8(xml);
        const wb = openWorkbook(zipSync(files));
        expect(() => wb.worksheetAt(0)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_CELL_REF',
                path: `/${path}`,
                cellRef: 'D1:D2',
            }),
        );
    });

    it('无公式的 Excel 工作簿仍声明计算特性', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/calculation-features.xlsx'));
        expect(wb.worksheet('Features')?.cell('A1').value).toBe(7);
        expect(wb.worksheet('Features')?.xmlDocument().findFirst('f')).toBeUndefined();
        const ext = wb.parts.workbook.extLst.find((x) => x.type === 'calcFeatures');
        expect(ext?.features.map((f) => f.name)).toEqual([
            'microsoft.com:RD',
            'microsoft.com:Single',
            'microsoft.com:FV',
            'microsoft.com:CNMTM',
            'microsoft.com:LET_WF',
            'microsoft.com:LAMBDA_WF',
            'microsoft.com:ARRAYTEXT_WF',
        ]);
    });

    it('在公式样张副本中添加前导等号后仍可展开共享公式并读取数组从属格', () => {
        const files = unzipSync(loadFixture('excel-native/worksheet/formulas.xlsx'));
        const sheet = 'xl/worksheets/sheet1.xml';
        const xml = strFromU8(files[sheet] ?? new Uint8Array());
        files[sheet] = strToU8(
            xml.replace(/(<f(?: [^>]*)?>)(SUM\(A1:A4\)|A1\*2|A1:A2\+1)</g, '$1=$2<'),
        );
        const wb = openWorkbook(zipSync(files));
        expect(wb.diagnostics()).toStrictEqual([]);
        const ws = wb.worksheetAt(0);
        expect(ws?.cell('B1').formula()?.text).toBe('SUM(A1:A4)');
        expect(ws?.cell('C4').formula()).toMatchObject({
            text: 'A4*2',
            masterPartModel: { text: '=A1*2' },
        });
        expect(ws?.cell('D2').formula()?.text).toBe('A1:A2+1');
        expect(wb.diagnostics().map((d) => d.rawValue)).toEqual([
            '=SUM(A1:A4)',
            '=A1*2',
            '=A1:A2+1',
        ]);
    });

    it('reads formulas.xlsx (normal, string/empty-string/bool caches, shared, and array formulas)', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/formulas.xlsx'));
        const sheet = wb.worksheetAt(0);

        expect(sheet?.cell('B1')).toMatchObject({
            value: 100,
            valueType: 'number',
        });
        expect(sheet?.cell('B1').formula()).toMatchObject({
            type: 'normal',
            text: 'SUM(A1:A4)',
            isMaster: true,
            masterRef: 'B1',
            si: undefined,
            range: undefined,
            isDynamic: false,
        });
        expect(sheet?.cell('B1').partModel?.f).toMatchObject({
            t: undefined,
            text: 'SUM(A1:A4)',
        });

        expect(sheet?.cell('B2')).toMatchObject({ value: 'OK', valueType: 'string' });
        expect(sheet?.cell('B3')).toMatchObject({ value: '', valueType: 'string' });
        expect(sheet?.cell('B4')).toMatchObject({ value: true, valueType: 'boolean' });

        expect(sheet?.cell('C1').partModel?.f).toMatchObject({
            t: 'shared',
            text: 'A1*2',
            ref: 'C1:C4',
            si: 0,
        });
        expect(sheet?.cell('C1').formula()).toMatchObject({
            type: 'shared',
            text: 'A1*2',
            isMaster: true,
            masterRef: 'C1',
            si: 0,
            isDynamic: false,
        });
        expect(sheet?.cell('C1').formula()?.range?.ref).toBe('C1:C4');
        expect(sheet?.cell('C2').partModel?.f).toMatchObject({
            t: 'shared',
            text: undefined,
            si: 0,
        });
        expect(sheet?.cell('C2').formula()).toMatchObject({
            type: 'shared',
            text: 'A2*2',
            isMaster: false,
            masterRef: 'C1',
            si: 0,
            isDynamic: false,
        });
        expect(sheet?.cell('C2').formula()?.range?.ref).toBe('C1:C4');
        expect(sheet?.cell('C4').formula()?.text).toBe('A4*2');
        expect(sheet?.cell('C2').value).toBe(40);
        expect(sheet?.cell('C4').value).toBe(80);

        expect(sheet?.cell('D1').partModel?.f).toMatchObject({
            t: 'array',
            text: 'A1:A2+1',
            ref: 'D1:D2',
        });
        expect(sheet?.cell('D1').formula()).toMatchObject({
            type: 'array',
            text: 'A1:A2+1',
            isMaster: true,
            masterRef: 'D1',
            isDynamic: false,
        });
        expect(sheet?.cell('D1').formula()?.range?.ref).toBe('D1:D2');
        expect(sheet?.cell('D1').value).toBe(11);
        expect(sheet?.cell('D2').partModel?.f).toBeUndefined();
        expect(sheet?.cell('D2').formula()).toMatchObject({
            type: 'array',
            text: 'A1:A2+1',
            isMaster: false,
            masterRef: 'D1',
            isDynamic: false,
            partModel: undefined,
        });
        expect(sheet?.cell('D2').formula()?.range?.ref).toBe('D1:D2');
        expect(sheet?.cell('D2').value).toBe(21);
        expect(wb.diagnostics()).toStrictEqual([]);
    });

    it('Excel 原生 OFFSET 动态数组与传统数组的从属格携带空公式', () => {
        const wb = openWorkbook(
            loadFixture('excel-native/worksheet/volatile-array-followers.xlsx'),
        );
        const ws = wb.worksheetAt(0);
        for (const col of ['C', 'D']) {
            for (const row of [2, 3]) {
                const cell = ws?.cell(`${col}${row}`);
                expect(cell?.value).toBe(row);
                expect(cell?.formula()).toMatchObject({
                    type: 'array',
                    text: 'OFFSET(A1,0,0,3,1)',
                    range: { ref: `${col}1:${col}3` },
                    masterRef: `${col}1`,
                    isMaster: false,
                    isDynamic: col === 'C',
                    partModel: { ca: true, text: undefined },
                    masterPartModel: { t: 'array', aca: true, ca: true },
                });
            }
        }
    });

    it('reads arrays-and-data-tables.xlsx (CSE arrays, dynamic arrays, #SPILL!, and 1D/2D data tables)', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/arrays-and-data-tables.xlsx'));
        const arraysSheet = wb.worksheetAt(0);
        const dtSheet = wb.worksheetAt(1);

        // 多格与单格 CSE 数组
        expect(arraysSheet?.cell('D1').formula()).toMatchObject({
            type: 'array',
            text: 'A1:A3*10',
            isMaster: true,
            masterRef: 'D1',
            isDynamic: false,
        });
        expect(arraysSheet?.cell('D3').formula()).toMatchObject({
            type: 'array',
            text: 'A1:A3*10',
            isMaster: false,
            masterRef: 'D1',
            isDynamic: false,
            partModel: undefined,
        });
        expect(arraysSheet?.cell('D3').formula()?.range?.ref).toBe('D1:D3');
        expect(arraysSheet?.cell('E1').formula()).toMatchObject({
            type: 'array',
            text: 'SUM(A1:A3*2)',
            isMaster: true,
            isDynamic: false,
        });

        // 多格、单格与阻塞 #SPILL! 动态数组
        expect(arraysSheet?.cell('F1').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.SEQUENCE(3,1)',
            isMaster: true,
            masterRef: 'F1',
            isDynamic: true,
        });
        expect(arraysSheet?.cell('F3').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.SEQUENCE(3,1)',
            isMaster: false,
            masterRef: 'F1',
            isDynamic: true,
            partModel: undefined,
        });
        expect(arraysSheet?.cell('F3').formula()?.range?.ref).toBe('F1:F3');
        expect(arraysSheet?.cell('G1').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.SEQUENCE(1,1)',
            isMaster: true,
            isDynamic: true,
        });
        expect(arraysSheet?.cell('I1').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.UNIQUE(A1:A1)',
            isMaster: true,
            isDynamic: true,
        });
        expect(arraysSheet?.cell('H1').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.SEQUENCE(3,1)',
            isMaster: true,
            isDynamic: true,
        });
        expect(arraysSheet?.cell('H1').valueType).toBe('error');

        // 1D 列、1D 行与 2D 模拟运算表
        expect(dtSheet?.cell('D3').formula()).toMatchObject({
            type: 'dataTable',
            text: undefined,
            isMaster: true,
            masterRef: 'D3',
            isDynamic: false,
            masterPartModel: { t: 'dataTable', ref: 'D3:D5', dt2D: false, dtr: false, r1: 'A1' },
        });
        expect(dtSheet?.cell('D5').formula()).toMatchObject({
            type: 'dataTable',
            text: undefined,
            isMaster: false,
            masterRef: 'D3',
            partModel: undefined,
            masterPartModel: { t: 'dataTable', ref: 'D3:D5', dt2D: false, dtr: false, r1: 'A1' },
        });
        expect(dtSheet?.cell('H3').formula()).toMatchObject({
            type: 'dataTable',
            text: undefined,
            isMaster: false,
            masterRef: 'G3',
            partModel: undefined,
            masterPartModel: { t: 'dataTable', ref: 'G3:I3', dt2D: false, dtr: true, r1: 'A1' },
        });
        expect(dtSheet?.cell('E10').formula()).toMatchObject({
            type: 'dataTable',
            text: undefined,
            isMaster: false,
            masterRef: 'D9',
            partModel: undefined,
            masterPartModel: {
                t: 'dataTable',
                ref: 'D9:E10',
                dt2D: true,
                dtr: true,
                r1: 'A1',
                r2: 'A2',
            },
        });
        expect(dtSheet?.cell('E10').formula()?.range?.ref).toBe('D9:E10');
    });

    it('reads used-range.xlsx (empty, single non-A1 cell, sparse, and styled/merged bounds)', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/used-range.xlsx'));

        expect(wb.worksheet('Empty')?.dimension()).toMatchObject({
            ref: 'A1',
            startRow: 1,
            startCol: 1,
            endRow: 1,
            endCol: 1,
        });
        expect(wb.worksheet('Empty')?.usedRange()).toBeUndefined();
        expect(wb.worksheet('Empty')?.parts.worksheet.rows.size).toBe(0);

        expect(wb.worksheet('SingleCell')?.dimension()).toMatchObject({
            ref: 'C4',
            startRow: 4,
            startCol: 3,
            endRow: 4,
            endCol: 3,
        });
        expect(wb.worksheet('SingleCell')?.usedRange()?.ref).toBe('C4');
        expect(wb.worksheet('SingleCell')?.cell('C4').value).toBe(42);

        expect(wb.worksheet('Sparse')?.dimension()).toMatchObject({
            ref: 'B2:E7',
            startRow: 2,
            startCol: 2,
            endRow: 7,
            endCol: 5,
        });
        expect(wb.worksheet('Sparse')?.usedRange()?.ref).toBe('B2:E7');

        const styledMerged = wb.worksheet('StyledAndMerged');
        expect(styledMerged?.dimension()).toMatchObject({
            ref: 'B2:F5',
            startRow: 2,
            startCol: 2,
            endRow: 5,
            endCol: 6,
        });
        expect(styledMerged?.mergedRanges().map((m) => m.ref)).toEqual(['B2:D3']);
        expect(styledMerged?.cell('C2').mergedRange()?.ref).toBe('B2:D3');
    });

    it('reads merged-cells.xlsx (absent <mergeCells> and horizontal/vertical/block merges)', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/merged-cells.xlsx'));

        const noMerge = wb.worksheet('NoMerge');
        expect(noMerge?.mergedRanges()).toEqual([]);

        const merges = wb.worksheet('Merges');
        expect(merges?.dimension()?.ref).toBe('A1:E5');
        expect(merges?.mergedRanges().map((m) => m.ref)).toEqual(['A1:C1', 'A3:A5', 'C3:E5']);
        expect(merges?.parts.worksheet.mergeCells[2]).toEqual({ ref: 'C3:E5' });
        expect(merges?.cell('C3').value).toBe('Block');
        expect(merges?.cell('D4')).toMatchObject({ value: null, valueType: 'empty' });
        expect(merges?.cell('D4').mergedRange()?.ref).toBe('C3:E5');
    });

    it('reads rows-and-columns.xlsx (sheetFormatPr, cols ranges, and row attributes incl. cell-less rows)', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/rows-and-columns.xlsx'));

        const def = wb.worksheet('DefaultSheet');
        expect(def?.parts.worksheet.sheetFormatPr).toMatchObject({
            baseColWidth: 10,
            defaultRowHeight: 16,
            outlineLevelRow: undefined,
            outlineLevelCol: undefined,
        });
        expect(def?.parts.worksheet.cols).toEqual([]);
        expect(def?.parts.worksheet.rows.size).toBe(0);

        const sheet = wb.worksheet('ColsAndRows');
        expect(sheet?.parts.worksheet.sheetFormatPr).toMatchObject({
            baseColWidth: 10,
            defaultRowHeight: 16,
            outlineLevelRow: 1,
            outlineLevelCol: 1,
        });

        expect(sheet?.parts.worksheet.cols).toHaveLength(6);
        expect(sheet?.col(1).partModel).toMatchObject({
            min: 1,
            max: 1,
            width: 25.83203125,
            customWidth: true,
        });
        expect(sheet?.col('A').partModel).toBe(sheet?.col(1).partModel);
        // B:C 合并为单条 <col min="2" max="3">
        expect(sheet?.col('b')).toMatchObject({ col: 2, exists: true, width: 18.83203125 });
        expect(sheet?.col('C')).toMatchObject({ col: 3, exists: true, width: 18.83203125 });
        expect(sheet?.col('b').partModel).toBe(sheet?.col('C').partModel);
        expect(sheet?.col(2).partModel).toMatchObject({
            min: 2,
            max: 3,
            width: 18.83203125,
            customWidth: true,
        });
        expect(sheet?.col(4)).toMatchObject({ width: 0, hidden: true });
        expect(sheet?.col(4).partModel).toMatchObject({ min: 4, max: 4, width: 0, hidden: true });
        expect(sheet?.col(5).partModel).toMatchObject({
            min: 5,
            max: 5,
            bestFit: true,
            customWidth: true,
        });
        expect(sheet?.col(6).partModel).toMatchObject({
            min: 6,
            max: 7,
            outlineLevel: 1,
            customWidth: undefined,
        });
        expect(sheet?.col(8).partModel).toMatchObject({
            min: 8,
            max: 8,
            style: 1,
            customWidth: undefined,
        });
        expect(sheet?.col(99).partModel).toBeUndefined();

        expect(Array.from(sheet?.parts.worksheet.rows.keys() ?? [])).toEqual([1, 2, 3, 4, 5, 6, 8]);
        expect(sheet?.row(1).height).toBeUndefined();
        expect(sheet?.row(2).height).toBe(32);
        expect(sheet?.row(3).hidden).toBe(true);
        expect(sheet?.row(8)).toMatchObject({ exists: true, height: 40 });
        expect(sheet?.row(1).partModel).toMatchObject({
            row: 1,
            ht: undefined,
            customHeight: undefined,
        });
        expect(sheet?.row(2).partModel).toMatchObject({ row: 2, ht: 32, customHeight: true });
        expect(sheet?.row(3).partModel).toMatchObject({ row: 3, hidden: true });
        expect(sheet?.row(4).partModel).toMatchObject({
            row: 4,
            s: 1,
            customFormat: true,
        });
        expect(sheet?.row(4).partModel?.cells.size).toBe(0);
        expect(sheet?.row(5).partModel).toMatchObject({ row: 5, outlineLevel: 1 });
        expect(sheet?.row(5).partModel?.cells.size).toBe(0);
        expect(sheet?.row(8).partModel).toMatchObject({
            row: 8,
            ht: 40,
            customHeight: true,
        });
        expect(sheet?.row(8).partModel?.cells.size).toBe(0);
        expect(sheet?.row(7).partModel).toBeUndefined();
        expect(sheet?.cell(1, 5).value).toBe('AutoFittedLongHeaderText');

        const nonEmptyRefs = [...(sheet?.iterCells() ?? [])].map((c) => c.ref);
        expect(nonEmptyRefs).toEqual(['A1', 'E1', 'A2', 'A3']);
    });

    it.each([
        ['excel-native/styles/column-before-row.xlsx', 1, 2, 9],
        ['excel-native/styles/row-before-column.xlsx', 2, 1, 2],
    ] as const)('行列交叉位置的独立格式记录 %s', (file, colIndex, rowIndex, formatId) => {
        const ws = openWorkbook(loadFixture(file)).worksheet('Axes');
        const col = ws?.col('B').declaredStyle();
        const row = ws?.row(4).declaredStyle();
        expect(col?.index).toBe(colIndex);
        expect(row?.index).toBe(rowIndex);
        expect(col?.partModel.numFmtId).toBe(2);
        expect(row?.partModel.numFmtId).toBe(9);
        expect(ws?.cell('B2').declaredStyle()).toBe(col);
        expect(ws?.cell('A4').declaredStyle()).toBe(row);

        // B4 先填值，C4 后填值，D4 从未填值。三格都写出同一条独立 XF。
        const intersection = ws?.cell('B4').declaredStyle();
        expect(intersection?.index).toBe(3);
        expect(intersection?.font).toMatchObject({ bold: true, italic: true });
        expect(intersection?.partModel.numFmtId).toBe(formatId);
        expect(ws?.cell('C4').declaredStyle()).toBe(intersection);
        expect(ws?.cell('D4').declaredStyle()).toBe(intersection);
        expect(ws?.cell('D4').value).toBeNull();
        expect(ws?.cell('B3').exists).toBe(false);
        expect(ws?.cell('E4').exists).toBe(false);
    });

    it('默认单元格格式可以与 Normal 的数字格式不同', () => {
        const wb = openWorkbook(loadFixture('synthetic/styles/default-cell-number-format.xlsx'));
        const styles = wb.parts.styles();
        const normal = styles?.cellStyles.find((s) => s.builtinId === 0);
        if (!styles || !normal) throw new Error('缺少 Normal');
        const ws = wb.worksheet('Axes');
        const base = wb.defaultStyle();
        expect(ws?.cell('A1').style()).toBe(base);
        expect(wb.normalStyle()?.numFmt?.id).toBe(0);
        expect(styles.cellStyleXfs[normal.xfId]?.numFmtId).toBe(0);
        expect(base?.partModel).toBe(styles.cellXfs[0]);
        expect(base?.numFmt.id).toBe(2);
        expect(base?.index).toBe(0);
        expect(ws?.cell('C1').style()).toBe(base);
        expect(ws?.cell('G1').style()?.index).toBe(1);
    });

    it('逐项区分交叉样张中缺失、空白、省略索引、显式零与独立 XF', () => {
        const ws = openWorkbook(
            loadFixture('synthetic/styles/row-column-intersection.xlsx'),
        ).worksheet('Axes');
        expect(ws?.row(2).partModel?.customFormat).toBe(true);
        expect(ws?.row(3).partModel?.customFormat).toBe(false);
        expect(ws?.row(4).partModel?.customFormat).toBeUndefined();
        expect(ws?.row(5).declaredStyle()?.index).toBe(0);
        expect(ws?.row(6).declaredStyle()).toBeUndefined();
        expect(ws?.col('G').declaredStyle()?.index).toBe(1);
        expect(ws?.col('M').declaredStyle()?.index).toBe(0);
        expect([1, 2, 3, 4, 5, 6, 7].map((r) => ws?.cell(r, 7).style()?.index)).toEqual([
            1, 2, 1, 1, 0, 0, 1,
        ]);
        for (const r of [1, 2, 3, 4, 5, 6]) {
            for (const start of [1, 7, 13]) {
                const cells = Array.from({ length: 6 }, (_, i) => ws?.cell(r, start + i));
                expect(cells.map((c) => c?.exists)).toEqual([false, true, true, true, true, true]);
                expect(cells.map((c) => c?.value)).toEqual([null, null, 7, 7, 7, null]);
                expect(cells.map((c) => c?.declaredStyle()?.index)).toEqual([
                    undefined,
                    undefined,
                    undefined,
                    0,
                    4,
                    0,
                ]);
            }
        }
    });

    it('Excel 重存后，行样式零值在有列样式的位置留下无索引空格', () => {
        const ws = openWorkbook(
            loadFixture('excel-resaved/styles/row-column-intersection.xlsx'),
        ).worksheet('Axes');
        expect(ws?.col('M').exists).toBe(false);
        expect(ws?.row(2).declaredStyle()?.index).toBe(2);
        for (const r of [3, 4, 5, 6]) {
            expect(ws?.row(r).declaredStyle()).toBeUndefined();
        }
        expect(ws?.cell('G2').exists).toBe(false);
        for (const ref of ['G5', 'G6', 'H2', 'L2']) {
            expect(ws?.cell(ref).exists).toBe(true);
            expect(ws?.cell(ref).declaredStyle()).toBeUndefined();
            expect(ws?.cell(ref).value).toBeNull();
        }
        expect(ws?.cell('K2').declaredStyle()?.index).toBe(3);
        expect(ws?.cell('K2').declaredStyle()?.numFmt?.formatCode).toBe('0.0000');
    });

    it('区分同一工作表中共享的 XF、单独声明的 XF 与省略的索引', () => {
        const wb = openWorkbook(loadFixture('excel-native/styles/direct-references.xlsx'));
        const ws = wb.worksheet('Direct');
        const shared = ws?.cell('D1').declaredStyle();
        expect(shared?.index).toBe(1);
        expect(shared?.font?.bold).toBe(true);
        expect(shared?.partModel).toBe(wb.parts.styles()?.cellXfs[1]);
        expect(ws?.row(4).partModel?.customFormat).toBe(true);
        expect(ws?.row(4).declaredStyle()).toBe(shared);
        expect(ws?.col('B').declaredStyle()).toBe(shared);
        expect(ws?.col('C').declaredStyle()).toBe(shared);

        const distinct = ws?.cell('B4').declaredStyle();
        expect(distinct?.index).toBe(2);
        expect(distinct?.font).toMatchObject({ bold: true, italic: true });
        expect(ws?.cell('E1').value).toBe(42);
        expect(ws?.cell('E1').declaredStyle()).toBeUndefined();
        expect(ws?.cell('B2').exists).toBe(false);
        expect(ws?.cell('B2').declaredStyle()).toBeUndefined();
        expect(ws?.cell('E4').declaredStyle()).toBeUndefined();
        expect(ws?.cell('C4').declaredStyle()).toBeUndefined();
        expect(ws?.cell('F1').declaredStyle()?.numFmt).toMatchObject({
            id: 176,
            formatCode: '0.0000',
        });
        expect(Array.from(ws?.iterCells() ?? [], (cell) => cell.ref)).toEqual([
            'D1',
            'E1',
            'F1',
            'B4',
        ]);
    });

    it('在 Excel 样张的人工副本中保留显式零索引', () => {
        const parts = unzipSync(loadFixture('excel-native/styles/direct-references.xlsx'));
        const path = 'xl/worksheets/sheet1.xml';
        const original = parts[path];
        if (!original) throw new Error('Missing sheet1.xml');
        const xml = strFromU8(original);
        function variant(sheetXml: string) {
            return openWorkbook(zipSync({ ...parts, [path]: strToU8(sheetXml) })).worksheet(
                'Direct',
            );
        }

        const cell = variant(xml.replace('<c r="E1">', '<c r="E1" s="0">'));
        expect(cell?.cell('E1').declaredStyle()?.index).toBe(0);
        expect(cell?.cell('E1').value).toBe(42);
        const axes = variant(
            xml
                .replace('style="1"', 'style="0"')
                .replace('s="1" customFormat="1"', 's="0" customFormat="1"'),
        );
        expect(axes?.row(4).declaredStyle()?.index).toBe(0);
        expect(axes?.col('B').declaredStyle()?.index).toBe(0);
        expect(axes?.cell('B4').declaredStyle()?.index).toBe(2);
        expect(axes?.cell('D1').declaredStyle()?.index).toBe(1);
    });

    it('从 Excel 样张读取行列共享的 XF 和单元格直接引用的组件', () => {
        const sheet = (name: string) => openWorkbook(loadFixture(name)).worksheetAt(0);
        const ws = openWorkbook(
            loadFixture('excel-native/worksheet/rows-and-columns.xlsx'),
        ).worksheet('ColsAndRows');
        const rowStyle = ws?.row(4).declaredStyle();
        expect(rowStyle?.index).toBe(1);
        expect(ws?.col('H').declaredStyle()).toBe(rowStyle);
        expect(
            sheet('excel-native/styles/fonts.xlsx')?.cell('A1').declaredStyle()?.font?.bold,
        ).toBe(true);
        expect(
            sheet('excel-native/styles/fills.xlsx')?.cell('A3').declaredStyle()?.fill?.patternType,
        ).toBe('lightTrellis');
        expect(
            sheet('excel-native/styles/borders.xlsx')?.cell('B2').declaredStyle()?.border?.bottom
                ?.style,
        ).toBe('double');
        const xfs = sheet('excel-native/styles/alignment-protection.xlsx');
        expect(xfs?.cell('A4').declaredStyle()?.alignment?.textRotation).toBe(45);
        expect(xfs?.cell('A7').declaredStyle()?.protection?.locked).toBe(false);
        const formats = sheet('excel-native/styles/number-formats.xlsx');
        const builtIn = formats?.cell('A1').declaredStyle();
        expect(builtIn?.partModel.numFmtId).toBe(4);
        expect(builtIn?.numFmt?.formatCode).toBe('#,##0.00');
        expect(builtIn?.numFmt?.partModel).toBeUndefined();
        expect(formats?.cell('A4').declaredStyle()?.numFmt?.formatCode).toBe('0.00"元"');
    });

    it('reads number-formats.xlsx (<numFmts> custom formats vs omitted built-in format)', () => {
        const wb = openWorkbook(loadFixture('excel-native/styles/number-formats.xlsx'));
        const styles = wb.parts.styles();

        expect(styles).toBeDefined();
        expect(styles?.path).toBe('/xl/styles.xml');
        expect(styles?.colors).toBeUndefined();
        expect(styles?.numFmts).toEqual([
            { numFmtId: 176, formatCode: '"¥"#,##0.00;[Red]\\-"¥"#,##0.00' },
            { numFmtId: 177, formatCode: 'yyyy\\-mm\\-dd' },
            { numFmtId: 178, formatCode: '0.00"元"' },
        ]);
        expect(styles?.xmlDocument().root.name).toBe('styleSheet');
    });

    it('reads fonts.xlsx (<fonts> bold/italic/strike/underlines/vertAlign/theme fonts)', () => {
        const wb = openWorkbook(loadFixture('excel-native/styles/fonts.xlsx'));
        const styles = wb.parts.styles();

        expect(styles?.fonts).toHaveLength(26);
        expect(styles?.fonts[0]).toMatchObject({
            name: '等线',
            sz: 12,
            family: 2,
            charset: 134,
            scheme: 'minor',
            color: { theme: 1 },
            b: undefined,
            i: undefined,
        });
        expect(styles?.fonts[2]).toMatchObject({
            name: '等线 Light',
            sz: 18,
            scheme: 'major',
            color: { theme: 3 },
        });
        // fonts[18] 省略 <color>
        expect(styles?.fonts[18]?.color).toBeUndefined();
        // Arial 14pt 粗斜体红字（非主题字体省略 scheme 与 charset）
        expect(styles?.fonts[19]).toMatchObject({
            name: 'Arial',
            sz: 14,
            b: true,
            i: true,
            color: { rgb: 'FFFF0000' },
            family: 2,
            scheme: undefined,
            charset: undefined,
        });
        expect(styles?.fonts[20]).toMatchObject({ strike: true, u: 'single' });
        expect(styles?.fonts[21]).toMatchObject({ u: 'double' });
        expect(styles?.fonts[22]).toMatchObject({ u: 'singleAccounting' });
        expect(styles?.fonts[23]).toMatchObject({ u: 'doubleAccounting' });
        expect(styles?.fonts[24]).toMatchObject({ vertAlign: 'superscript' });
        expect(styles?.fonts[25]).toMatchObject({ vertAlign: 'subscript' });
    });

    it('reads fills.xlsx (<fills> reserved none/gray125, theme+tint, solid RGB, and patterns)', () => {
        const wb = openWorkbook(loadFixture('excel-native/styles/fills.xlsx'));
        const styles = wb.parts.styles();

        expect(styles?.fills).toHaveLength(36);
        expect(styles?.fills[0]).toEqual({
            patternFill: { patternType: 'none', fgColor: undefined, bgColor: undefined },
            gradientFill: undefined,
        });
        expect(styles?.fills[1]).toEqual({
            patternFill: { patternType: 'gray125', fgColor: undefined, bgColor: undefined },
            gradientFill: undefined,
        });
        expect(styles?.fills[10]?.patternFill).toMatchObject({
            patternType: 'solid',
            fgColor: { theme: 4, tint: 0.79998168889431442 },
            bgColor: { indexed: 65 },
        });
        expect(styles?.fills[33]?.patternFill).toMatchObject({
            patternType: 'solid',
            fgColor: { rgb: 'FFFFFF00' },
            bgColor: { indexed: 64 },
        });
        expect(styles?.fills[34]?.patternFill).toMatchObject({
            patternType: 'gray125',
            fgColor: { rgb: 'FF0000FF' },
            bgColor: { rgb: 'FFFFFFC8' },
        });
        expect(styles?.fills[35]?.patternFill).toMatchObject({
            patternType: 'lightTrellis',
            fgColor: { rgb: 'FFFF0000' },
            bgColor: undefined,
        });
    });

    it('reads borders.xlsx (<borders> empty sides, mixed edge styles/colors, and diagonals)', () => {
        const wb = openWorkbook(loadFixture('excel-native/styles/borders.xlsx'));
        const styles = wb.parts.styles();

        expect(styles?.borders).toHaveLength(14);
        // 默认边框显式写出 5 个空侧边元素，start/end/vertical/horizontal 未写出
        expect(styles?.borders[0]).toEqual({
            diagonalUp: undefined,
            diagonalDown: undefined,
            outline: undefined,
            left: { style: undefined, color: undefined },
            right: { style: undefined, color: undefined },
            start: undefined,
            end: undefined,
            top: { style: undefined, color: undefined },
            bottom: { style: undefined, color: undefined },
            diagonal: { style: undefined, color: undefined },
            vertical: undefined,
            horizontal: undefined,
        });
        expect(styles?.borders[10]).toMatchObject({
            left: { style: 'mediumDashed', color: { indexed: 64 } },
            right: { style: 'thick', color: { rgb: 'FFFF0000' } },
            top: { style: 'thin', color: { indexed: 64 } },
            bottom: { style: 'double', color: { indexed: 64 } },
            diagonal: { style: undefined, color: undefined },
        });
        expect(styles?.borders[11]).toMatchObject({
            diagonalUp: true,
            diagonalDown: undefined,
            diagonal: { style: 'thin', color: { rgb: 'FF0000FF' } },
        });
        expect(styles?.borders[12]).toMatchObject({
            diagonalUp: undefined,
            diagonalDown: true,
            diagonal: { style: 'dotted', color: { rgb: 'FF008000' } },
        });
        expect(styles?.borders[13]).toMatchObject({
            diagonalUp: true,
            diagonalDown: true,
            diagonal: { style: 'thin', color: { indexed: 64 } },
        });
    });

    it('reads alignment-protection.xlsx (<cellXfs>, <cellStyleXfs>, <cellStyles>, alignment, and protection)', () => {
        const wb = openWorkbook(loadFixture('excel-native/styles/alignment-protection.xlsx'));
        const styles = wb.parts.styles();

        expect(styles?.cellStyleXfs).toHaveLength(42);
        expect(styles?.cellStyleXfs[0]).toMatchObject({
            numFmtId: 0,
            fontId: 0,
            fillId: 0,
            borderId: 0,
            xfId: undefined,
            alignment: { vertical: 'center' },
        });
        expect(styles?.cellStyleXfs[1]).toMatchObject({
            fontId: 2,
            applyNumberFormat: false,
            applyFont: undefined,
            applyFill: false,
            applyBorder: false,
            applyAlignment: false,
            applyProtection: false,
        });

        expect(styles?.cellXfs).toHaveLength(8);
        expect(styles?.cellXfs[1]).toMatchObject({
            xfId: 0,
            applyAlignment: true,
            alignment: { horizontal: 'center', vertical: 'top', wrapText: true },
        });
        expect(styles?.cellXfs[2]?.alignment).toMatchObject({ horizontal: 'left', indent: 2 });
        expect(styles?.cellXfs[3]?.alignment).toMatchObject({ shrinkToFit: true });
        expect(styles?.cellXfs[4]?.alignment).toMatchObject({ textRotation: 45 });
        // 顺时针 -30° 在 OOXML 中存储为 120，竖排为 255
        expect(styles?.cellXfs[5]?.alignment).toMatchObject({ textRotation: 120 });
        expect(styles?.cellXfs[6]?.alignment).toMatchObject({ textRotation: 255 });
        expect(styles?.cellXfs[7]).toMatchObject({
            applyProtection: true,
            protection: { locked: false, hidden: true },
        });

        expect(styles?.cellStyles).toHaveLength(42);
        expect(styles?.cellStyles.find((s) => s.builtinId === 0)).toEqual({
            name: '常规',
            xfId: 0,
            builtinId: 0,
            iLevel: undefined,
            hidden: undefined,
            customBuiltin: undefined,
            uid: undefined,
            extLst: [],
        });
    });

    it('原生表格样张的副本区分行扩展和单元格扩展，不改变值和相邻行', () => {
        const files = unzipSync(loadFixture('excel-native/styles/conditional-table-formats.xlsx'));
        const key = 'xl/worksheets/sheet1.xml';
        const bytes = files[key];
        assert.isDefined(bytes);
        const ext = (host: string) =>
            `<extLst><ext uri="urn:${host}"><p:flag xmlns:p="urn:fixture" host="${host}"/></ext></extLst>`;
        files[key] = strToU8(
            strFromU8(bytes)
                .replace('</c>', `${ext('cell')}</c>`)
                .replace('</row>', `${ext('row')}</row>`),
        );
        const sheet = openWorkbook(zipSync(files)).worksheetAt(0);
        const rows = sheet?.parts.worksheet.rows;
        const row = rows?.get(1);
        expect(row?.extLst[0]?.node.child('flag', 'urn:fixture')?.attr('host')).toBe('row');
        expect(row?.cells.get(1)?.extLst[0]?.node.child('flag', 'urn:fixture')?.attr('host')).toBe(
            'cell',
        );
        expect(row?.cells.get(2)?.extLst).toEqual([]);
        expect(rows?.get(2)?.extLst).toEqual([]);
        expect(sheet?.cell('B2').value).toBe(5);
    });

    it('reads conditional-table-formats.xlsx (<dxfs> conditional formatting diff & <tableStyles> defaults)', () => {
        const wb = openWorkbook(loadFixture('excel-native/styles/conditional-table-formats.xlsx'));
        const styles = wb.parts.styles();

        expect(styles?.dxfs).toHaveLength(1);
        expect(styles?.dxfs[0]).toMatchObject({
            font: {
                b: true,
                i: false,
                color: { rgb: 'FF9C0006' },
            },
            fill: {
                patternFill: {
                    patternType: undefined,
                    fgColor: undefined,
                    bgColor: { rgb: 'FFFFC7CE' },
                },
                gradientFill: undefined,
            },
            numFmt: undefined,
            alignment: undefined,
            border: undefined,
            protection: undefined,
        });
        expect(styles?.tableStyles).toEqual({
            count: 0,
            defaultTableStyle: 'TableStyleMedium2',
            defaultPivotStyle: 'PivotStyleLight16',
            tableStyles: [],
        });
    });

    it('定义名称与页签查找与 Excel 重存的公式缓存一致', () => {
        const wb = openWorkbook(loadFixture('excel-resaved/workbook/unicode-name-lookup.xlsx'));
        const data = wb.worksheet('Data');
        for (const [i, name] of ['Kısa', 'Kisa', 'KISA', 'KıSA'].entries()) {
            expect(Number(wb.definedName(name, { sheet: 'Data' })?.text)).toBe(
                data?.cell(`A${i + 1}`).value,
            );
            expect(wb.worksheet(name)?.cell('A1').value).toBe(data?.cell(`B${i + 1}`).value);
        }
    });

    it('reads defined-names.xlsx (<definedNames> global, sheet-scoped, and hidden names)', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/defined-names.xlsx'));

        expect(wb.parts.workbook.definedNames).toHaveLength(3);
        expect(wb.parts.workbook.definedNames[0]).toMatchObject({
            name: 'HiddenConst',
            text: '42',
            hidden: true,
            localSheetId: undefined,
        });
        expect(wb.parts.workbook.definedNames[1]).toMatchObject({
            name: 'LocalRate',
            text: '0.15',
            localSheetId: 0,
            hidden: undefined,
        });
        expect(wb.parts.workbook.definedNames[2]).toMatchObject({
            name: 'SalesTotal',
            text: 'Data!$A$2:$A$3',
            localSheetId: undefined,
            hidden: undefined,
        });
    });

    it('从 Excel 原生定义名称中分离表名后，直接按绝对地址读取值', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/defined-names.xlsx'));
        const text = wb.definedName('SalesTotal')?.text;
        assert.isDefined(text);
        const expr = parseFormula(text);
        assert(expr.type === 'ScopedRef');
        assert.isDefined(expr.prefix.sheet);
        const { start, end } = expr.target.range;
        const ref = text.slice(start, end);
        expect(ref).toBe('$A$2:$A$3');
        expect(wb.worksheet(expr.prefix.sheet)?.range(ref).values()).toEqual([[10], [20]]);
    });

    it('reads views-and-page-setup.xlsx (<sheetPr>, <sheetViews>, <pageMargins>, and <pageSetup>)', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/views-and-page-setup.xlsx'));
        const ws = wb.worksheetAt(0)?.parts.worksheet;

        expect(ws?.sheetPr).toMatchObject({
            tabColor: { rgb: 'FFFF0000' },
            pageSetUpPr: { fitToPage: true },
        });
        expect(ws?.sheetViews).toHaveLength(1);
        expect(ws?.sheetViews[0]).toMatchObject({
            workbookViewId: 0,
            showGridLines: false,
            tabSelected: true,
            zoomScale: 125,
            zoomScaleNormal: 125,
            pane: {
                xSplit: 1,
                ySplit: 1,
                topLeftCell: 'B2',
                activePane: 'bottomRight',
                state: 'frozenSplit',
            },
        });
        expect(ws?.sheetViews[0]?.selections).toHaveLength(3);
        expect(ws?.sheetViews[0]?.selections[2]).toEqual({
            pane: 'bottomRight',
            activeCell: undefined,
            activeCellId: undefined,
            sqref: undefined,
        });
        expect(ws?.pageMargins).toEqual({
            left: 0.5,
            right: 0.5,
            top: 0.75,
            bottom: 0.75,
            header: 0.25,
            footer: 0.25,
        });
        expect(ws?.pageSetup).toMatchObject({
            paperSize: 9,
            fitToWidth: undefined,
            fitToHeight: 2,
            orientation: 'landscape',
            horizontalDpi: 0,
            verticalDpi: 0,
        });
    });

    it.each(['long-filter', 'long-custom-filters', 'long-mixed-filters'])(
        '按工作表及表格的原始位置读取长文本筛选分支 %s',
        (name) => {
            const wb = openWorkbook(loadFixture(`excel-native/worksheet/${name}.xlsx`));
            const ws = wb.worksheet('Sheet1');
            const long = `Sample${'x'.repeat(250)}`;
            for (const part of [ws?.parts.worksheet, ws?.parts.tables()[0]]) {
                const col = part?.autoFilter?.filterColumns[0];
                expect(col?.customFilters).toBeUndefined();
                if (name === 'long-mixed-filters') {
                    expect(col?.alternateContent).toBeUndefined();
                    expect(col?.filters?.filters).toEqual([
                        {
                            type: 'alternateContent',
                            choices: [
                                {
                                    requires: 'x14',
                                    requiresNamespaces: [
                                        'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
                                    ],
                                    filters: [
                                        { type: 'filter', val: long },
                                        { type: 'filter', val: 'Beta' },
                                    ],
                                },
                            ],
                            fallback: { filters: [{ type: 'filter', val: 'Beta' }] },
                        },
                    ]);
                    continue;
                }
                expect(col?.filters).toBeUndefined();
                const alt = col?.alternateContent;
                expect(alt?.choices).toHaveLength(1);
                expect(alt?.choices[0]?.requires).toBe('x14');
                if (name === 'long-filter') {
                    expect(alt?.choices[0]?.filters?.filters).toEqual([
                        { type: 'filter', val: long },
                    ]);
                    expect(alt?.fallback?.customFilters?.customFilters).toEqual([
                        { operator: undefined, val: '' },
                        { operator: 'notEqual', val: ' ' },
                    ]);
                } else {
                    expect(alt?.choices[0]?.customFilters).toEqual({
                        and: true,
                        customFilters: [
                            { operator: 'greaterThanOrEqual', val: long },
                            { operator: 'notEqual', val: 'Beta' },
                        ],
                    });
                    expect(alt?.fallback).toBeUndefined();
                }
            }
        },
    );

    it('分别读取同一工作表上的区域筛选、排序和表格筛选', () => {
        const ws = openWorkbook(
            loadFixture('excel-native/worksheet/filter-and-sort.xlsx'),
        ).worksheet('Sheet1');
        const sheet = ws?.parts.worksheet;
        expect(sheet?.autoFilter).toMatchObject({
            ref: 'D1:E4',
            extLst: [],
            filterColumns: [{ colId: 0, extLst: [], filters: { filters: [{ val: 'A' }] } }],
        });
        expect(sheet?.autoFilter?.sortState).toBeUndefined();
        expect(sheet?.sortState).toMatchObject({
            ref: 'D2:E4',
            extLst: [],
            sortConditions: [{ ref: 'E2', descending: true }],
        });
        expect(ws?.parts.tables()[0]?.autoFilter).toMatchObject({
            ref: 'A1:B3',
            extLst: [],
            filterColumns: [
                {
                    colId: 1,
                    extLst: [],
                    customFilters: {
                        customFilters: [{ operator: 'greaterThan', val: '10' }],
                    },
                },
            ],
        });
    });

    it('复制工作表后表格和表列使用新标识，自动筛选保留原标识', () => {
        const wb = openWorkbook(loadFixture('excel-native/tables/copied-sheet-uids.xlsx'));
        const original = wb.worksheetAt(0);
        const copy = wb.worksheetAt(1);
        const sourceTable = original?.parts.tables()[0];
        const copiedTable = copy?.parts.tables()[0];
        const originalUid = '{B877A7A6-96FB-BF43-B73F-CDE59FABAD19}';

        expect(original?.parts.worksheet.uid).toBe('{00000000-0001-0000-0000-000000000000}');
        expect(copy?.parts.worksheet.uid).toBe('{EF99A83A-9E2F-564B-9D78-7D7E65694F5C}');
        expect(sourceTable?.uid).toBe(originalUid);
        expect(copiedTable?.uid).toBe('{A60F9531-85B1-4447-AFB4-C3AF63D6733C}');
        expect(sourceTable?.autoFilter?.uid).toBe(originalUid);
        expect(copiedTable?.autoFilter?.uid).toBe(originalUid);
        expect(sourceTable?.tableColumns.map((col) => col.uid)).toEqual([
            '{22E37A7B-A7B6-2445-BED2-F75A92B21497}',
            '{7B2C2C51-EF81-494D-AADD-E0ACE7631668}',
        ]);
        expect(copiedTable?.tableColumns.map((col) => col.uid)).toEqual([
            '{D1CEC1AD-84F5-DC48-88B9-56015298ECB2}',
            '{8FD6C630-6051-FF4F-B147-06DA7E20DAF4}',
        ]);
    });

    it('复制后链接各自保留标识，删除原外链后副本的关系编号改变', () => {
        const copied = openWorkbook(
            loadFixture('excel-native/worksheet/copied-hyperlinks.xlsx'),
        ).worksheet('Main');
        const remaining = openWorkbook(
            loadFixture('excel-native/worksheet/hyperlink-renumbered.xlsx'),
        ).worksheet('Main');
        const uid = '{0C1D4858-2B7B-3643-A149-24436083EB8C}';
        const target = 'https://example.com/docs';
        expect(copied?.hyperlinks().map((h) => [h.ref, h.partModel.uid])).toEqual([
            ['D1', '{9B291191-3D88-9C49-BAAA-F71A10B45071}'],
            ['D2', '{A636C51A-ACE3-6B42-800E-C0C7D0049B4B}'],
            ['H1', uid],
            ['H2', '{134ACE0C-E645-8547-8FB1-E8F486396F8F}'],
        ]);
        expect(copied?.cell('H1').hyperlink()).toMatchObject({
            target,
            partModel: { rId: 'rId2', uid },
        });
        expect(remaining?.cell('D1').hyperlink()).toBeUndefined();
        expect(remaining?.cell('H1').hyperlink()).toMatchObject({
            target,
            partModel: { rId: 'rId1', uid },
        });
        expect(remaining?.cell('H2').hyperlink()).toMatchObject({
            location: 'Main!A1',
            partModel: { rId: undefined, uid: '{134ACE0C-E645-8547-8FB1-E8F486396F8F}' },
        });
    });

    it('工作表加载时校验超链接标识，关系仍在查询链接时解析', () => {
        const files = unzipSync(
            loadFixture('excel-native/worksheet/links-filters-validation.xlsx'),
        );
        const part = 'xl/worksheets/sheet1.xml';
        const xml = files[part];
        if (!xml) throw new Error(part);
        const broken = strFromU8(xml).replace('r:id="rId1"', 'r:id="missing"');
        files[part] = strToU8(broken);
        const sheet = openWorkbook(zipSync(files)).worksheet('Main');
        expect(sheet?.parts.worksheet.hyperlinks[0]?.rId).toBe('missing');
        expect(() => sheet?.hyperlinks()).toThrow(/Hyperlink relationship/);

        files[part] = strToU8(broken.replace('{9B291191-3D88-9C49-BAAA-F71A10B45071}', 'bad'));
        const wb = openWorkbook(zipSync(files));
        expect(() => wb.worksheet('Main')).toThrow(
            expect.objectContaining({ code: 'INVALID_WORKSHEET', path: `/${part}` }),
        );
    });
    it('reads links-filters-validation.xlsx (<hyperlinks>, <dataValidations>, and <sheetPr filterMode>) and tableParts', () => {
        const wb = openWorkbook(
            loadFixture('excel-native/worksheet/links-filters-validation.xlsx'),
        );
        const mainSheet = wb.worksheet('Main');
        const ws = mainSheet?.parts.worksheet;

        expect(ws?.sheetPr?.filterMode).toBe(true);
        expect(ws?.autoFilter).toEqual({
            uid: '{00000000-0001-0000-0000-000000000000}',
            extLst: [],
            ref: 'A1:B4',
            filterColumns: [
                {
                    colId: 0,
                    alternateContent: undefined,
                    extLst: [],
                    hiddenButton: undefined,
                    showButton: undefined,
                    filters: {
                        blank: undefined,
                        calendarType: undefined,
                        filters: [{ type: 'filter', val: 'Alpha' }],
                        dateGroupItems: [],
                    },
                    top10: undefined,
                    customFilters: undefined,
                    dynamicFilter: undefined,
                    colorFilter: undefined,
                    iconFilter: undefined,
                },
            ],
            sortState: undefined,
        });
        expect(ws?.hyperlinks).toEqual([
            {
                ref: 'D1',
                uid: '{9B291191-3D88-9C49-BAAA-F71A10B45071}',
                rId: 'rId1',
                location: undefined,
                tooltip: 'Open Docs',
                display: undefined,
            },
            {
                ref: 'D2',
                uid: '{A636C51A-ACE3-6B42-800E-C0C7D0049B4B}',
                rId: undefined,
                location: 'Main!A1',
                tooltip: undefined,
                display: 'Jump A1',
            },
        ]);
        expect(ws?.dataValidations?.dataValidations).toHaveLength(2);
        expect(ws?.dataValidations?.dataValidations[0]).toMatchObject({
            sqref: 'E1:E5',
            type: 'list',
            allowBlank: true,
            showInputMessage: true,
            showErrorMessage: true,
            errorTitle: 'Bad Choice',
            error: 'Must be Yes, No, or Maybe',
            promptTitle: 'Choice',
            prompt: 'Pick one',
            formula1: '"Yes,No,Maybe"',
            formula2: undefined,
        });
        expect(ws?.dataValidations?.dataValidations[1]).toMatchObject({
            sqref: 'F1:F5',
            type: 'whole',
            errorStyle: 'warning',
            operator: undefined,
            formula1: '1',
            formula2: '100',
        });

        const tblWb = openWorkbook(
            loadFixture('excel-native/styles/conditional-table-formats.xlsx'),
        );
        const tblSheet = tblWb.worksheetAt(0);
        const tblWs = tblSheet?.parts.worksheet;
        expect(tblWs?.tableParts).toEqual([{ rId: 'rId1' }]);
        expect(tblWs?.conditionalFormattings).toHaveLength(1);
        const block = tblSheet?.conditionalFormattings()[0];
        expect(tblSheet?.cell('B2').conditionalFormattings()).toHaveLength(1);
        expect(tblSheet?.cell('B2').conditionalFormattings()[0]).toBe(block);
        const rule = block?.rules[0];
        expect(rule).toMatchObject({ source: 'standard', dxfId: 0 });
        expect(rule?.style()?.partModel).toBe(tblWb.parts.styles()?.dxfs[0]);
        expect(rule?.style()?.font?.color?.rgb).toBe('9C0006');
        expect(rule?.style()?.fill?.bgColor?.rgb).toBe('FFC7CE');
        expect(tblSheet?.cell('A1').conditionalFormattings()).toEqual([]);
        expect(mainSheet?.cell('D1').hyperlink()).toMatchObject({
            ref: 'D1',
            target: 'https://example.com/docs',
            tooltip: 'Open Docs',
        });
        expect(mainSheet?.cell('D2').hyperlink()).toMatchObject({
            ref: 'D2',
            target: undefined,
            location: 'Main!A1',
            display: 'Jump A1',
        });
        expect(mainSheet?.cell('E3').dataValidations()).toMatchObject([
            {
                source: 'standard',
                formula1: '"Yes,No,Maybe"',
                errorTitle: 'Bad Choice',
                prompt: 'Pick one',
            },
        ]);
        const whole = mainSheet?.cell('F3').dataValidations()[0];
        expect(whole).toMatchObject({
            source: 'standard',
            operator: 'between',
            errorStyle: 'warning',
        });
        expect(whole?.partModel).toBe(ws?.dataValidations?.dataValidations[1]);
        expect(tblWs?.conditionalFormattings[0]).toMatchObject({
            sqref: 'B2:B3',
            cfRules: [
                {
                    type: 'cellIs',
                    dxfId: 0,
                    priority: 1,
                    stopIfTrue: true,
                    operator: 'greaterThan',
                    formulas: ['10'],
                },
            ],
        });
    });

    it('通过单元格批注的 partModel 读取同一份传统批注属性', () => {
        const files = unzipSync(loadFixture('excel-native/tables/comments-and-totals.xlsx'));
        const path = 'xl/comments1.xml';
        const bytes = files[path];
        assert.isDefined(bytes);
        const properties = `<commentPr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
            <anchor>
                <from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></from>
                <to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></to>
            </anchor>
        </commentPr>`;
        files[path] = strToU8(strFromU8(bytes).replace('</text>', `</text>${properties}`));
        const sheet = openWorkbook(zipSync(files)).worksheetAt(0);
        assert.isDefined(sheet);
        const pr = sheet.cell('A1').comment()?.partModel.commentPr;
        expect(pr?.anchor).toMatchObject({ from: { col: 2 }, to: { col: 4 } });
        expect(pr).toBe(sheet.parts.comments()?.commentList[0]?.commentPr);
        expect(sheet.cell('B2').comment()?.partModel.commentPr).toBeUndefined();
    });

    it('仅在查询涉及越界作者的批注时报告错误', () => {
        const files = unzipSync(loadFixture('excel-native/tables/comments-and-totals.xlsx'));
        const path = 'xl/comments1.xml';
        const xml = strFromU8(files[path] ?? new Uint8Array());
        files[path] = strToU8(xml.replace('authorId="0"', 'authorId="1"'));
        const sheet = openWorkbook(zipSync(files)).worksheetAt(0);
        if (!sheet) throw new Error('缺少工作表');
        const part = sheet.parts.comments();
        expect(part?.commentList[0]?.authorId).toBe(1);
        const error = expect.objectContaining({
            code: 'INVALID_COMMENTS',
            path: '/xl/comments1.xml',
            cellRef: 'A1',
        });
        expect(() => sheet.comments()).toThrow(error);
        expect(sheet.cell('B2').comment()?.author).toBe('fixture');
        expect(sheet.cell('C3').comment()).toBeUndefined();
        expect(() => sheet.cell('A1').comment()).toThrow(error);
        expect(sheet.parts.comments()).toBe(part);
    });

    it('从 comments-and-totals.xlsx 读取表格、汇总行、批注及原始声明', () => {
        const wb = openWorkbook(loadFixture('excel-native/tables/comments-and-totals.xlsx'));
        const sheet = wb.worksheetAt(0);
        const tables = sheet?.parts.tables() ?? [];

        expect(tables).toHaveLength(1);
        expect(sheet?.parts.tables()).toBe(tables);
        const table = wb.table('orderstable');
        if (!sheet || !table) throw new Error('缺少 OrdersTable 或所属工作表');
        expect(table.worksheet).toBe(sheet);
        expect(table.partModel).toBe(tables[0]);
        expect(wb.tables()[0]).toBe(table);
        expect(sheet.tables()[0]).toBe(table);
        expect(sheet.table('ORDERSTABLE')).toBe(table);
        for (const ref of ['A1', 'B2', 'B4']) expect(sheet.cell(ref).table()).toBe(table);
        expect(table.range.ref).toBe('A1:B4');
        expect(table.headerRange?.ref).toBe('A1:B1');
        expect(table.dataRange?.ref).toBe('A2:B3');
        expect(table.totalsRange?.ref).toBe('A4:B4');
        expect(table.column('Product')?.totalsRowLabel).toBe('Total');
        expect(table.column('Product')?.totalsRowFunction).toBe('none');
        const price = table.column('pRiCe');
        expect(price?.range.ref).toBe('B1:B4');
        expect(price?.headerRange?.ref).toBe('B1');
        expect(price?.dataRange?.values()).toEqual([[15], [5]]);
        expect(price?.totalsRange?.ref).toBe('B4');
        expect(price?.totalsRowFunction).toBe('sum');
        expect(sheet?.cell('Z9').table()).toBeUndefined();
        expect(tables[0]).toMatchObject({
            path: '/xl/tables/table1.xml',
            id: 1,
            name: 'OrdersTable',
            displayName: 'OrdersTable',
            ref: 'A1:B4',
            totalsRowCount: 1,
            autoFilter: { ref: 'A1:B3', filterColumns: [], sortState: undefined },
            tableStyleInfo: {
                name: 'TableStyleMedium9',
                showFirstColumn: false,
                showLastColumn: false,
                showRowStripes: true,
                showColumnStripes: false,
            },
        });
        expect(tables[0]?.tableColumns).toMatchObject([
            { id: 1, name: 'Product', totalsRowLabel: 'Total', totalsRowFunction: undefined },
            { id: 2, name: 'Price', totalsRowFunction: 'sum', totalsRowLabel: undefined },
        ]);
        expect(tables[0]?.xmlDocument().root.name).toBe('table');

        const comments = sheet?.parts.comments();
        expect(comments).toBeDefined();
        expect(sheet?.parts.comments()).toBe(comments);
        const a1Uid = '{94EB0250-1D35-9349-811D-E0107E86A381}';
        const b2Uid = '{ACFD5C56-5C85-5644-8926-E0E9142062C9}';
        expect(sheet?.comments().map((c) => c.partModel.uid)).toEqual([a1Uid, b2Uid]);
        expect(sheet?.cell('A1').comment()).toMatchObject({
            ref: 'A1',
            author: 'fixture',
            text: 'Header note',
            partModel: { uid: a1Uid },
        });
        expect(sheet?.cell('B2').comment()?.partModel.uid).toBe(b2Uid);
        expect(comments?.path).toBe('/xl/comments1.xml');
        expect(comments?.authors).toEqual(['fixture']);
        expect(comments?.commentList).toMatchObject([
            {
                ref: 'A1',
                authorId: 0,
                guid: undefined,
                shapeId: 0,
                uid: a1Uid,
                text: {
                    t: undefined,
                    r: [
                        {
                            t: 'Header note',
                            rPr: {
                                b: true,
                                sz: 10,
                                color: { rgb: 'FF000000' },
                                rFont: 'Microsoft YaHei UI',
                                charset: 134,
                            },
                        },
                    ],
                },
            },
            {
                ref: 'B2',
                authorId: 0,
                guid: undefined,
                shapeId: 0,
                uid: b2Uid,
                text: {
                    t: undefined,
                    r: [
                        {
                            t: 'Line 1\rLine 2',
                            rPr: { b: true, sz: 10 },
                        },
                    ],
                },
            },
        ]);
        expect(comments?.xmlDocument().root.name).toBe('comments');
    });

    it('reads rich-text.xlsx (multi-run <rPr> styles, superscript/subscript, and <rPh>/<phoneticPr>)', () => {
        const wb = openWorkbook(loadFixture('excel-resaved/worksheet/rich-text.xlsx'));
        const sheet = wb.worksheetAt(0);
        const sst = wb.parts.sharedStrings();

        expect(wb.sharedStrings()).toEqual(['Styled 2sub', '東京', 'InlineRun']);
        expect(sheet?.cell('A1').value).toBe('Styled 2sub');
        expect(sheet?.cell('A2').value).toBe('東京');
        expect(sheet?.cell('A3').value).toBe('InlineRun');
        expect(sheet?.cell('A1').richText?.r).toHaveLength(3);
        expect(sheet?.cell('A2').richText?.rPh).toEqual([{ sb: 0, eb: 2, t: 'トウキョウ' }]);

        expect(sst?.si[0]?.r).toHaveLength(3);
        expect(sst?.si[0]?.r[0]).toMatchObject({
            t: 'Styled ',
            rPr: {
                b: true,
                i: true,
                strike: true,
                u: 'double',
                sz: 14,
                color: { rgb: 'FFFF0000' },
                rFont: 'Arial',
                family: 2,
            },
        });
        expect(sst?.si[0]?.r[1]).toMatchObject({
            t: '2',
            rPr: {
                vertAlign: 'superscript',
                sz: 9,
                color: { theme: 4 },
                scheme: 'minor',
            },
        });
        expect(sst?.si[0]?.r[2]).toMatchObject({
            t: 'sub',
            rPr: {
                u: 'single',
                vertAlign: 'subscript',
                outline: true,
                shadow: true,
                extend: true,
            },
        });
        expect(sst?.si[1]).toEqual({
            t: '東京',
            r: [],
            rPh: [{ sb: 0, eb: 2, t: 'トウキョウ' }],
            phoneticPr: { fontId: 0, type: undefined, alignment: 'center' },
        });
        expect(sst?.si[2]?.r[0]).toMatchObject({
            t: 'Inline',
            rPr: { b: true, color: { rgb: 'FF0000FF' } },
        });
    });

    it('按声明顺序读取两个窗口的视图标识和标签设置，工作表仍保留数字索引', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/two-window-views.xlsx'));
        expect(
            wb.parts.workbook.bookViews.map(({ uid, showSheetTabs }) => [uid, showSheetTabs]),
        ).toEqual([
            ['{00000000-000D-0000-FFFF-FFFF00000000}', undefined],
            ['{E19696CD-B92D-2443-8A14-DB88B008FFA2}', false],
        ]);
        expect(
            wb.worksheetAt(0)?.parts.worksheet.sheetViews.map((view) => view.workbookViewId),
        ).toEqual([0, 1]);
    });

    it('打开工作簿时拒绝第二个窗口的非法视图标识', () => {
        const files = unzipSync(loadFixture('excel-native/workbook/two-window-views.xlsx'));
        const path = 'xl/workbook.xml';
        const original = files[path];
        if (!original) throw new Error('缺少 workbook.xml');
        const xml = strFromU8(original);
        files[path] = strToU8(xml.replace('{E19696CD-B92D-2443-8A14-DB88B008FFA2}', 'bad'));
        expect(() => openWorkbook(zipSync(files))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/workbook.xml' }),
        );
    });

    it('reads protection-header-footer.xlsx (<bookViews>, <calcPr>, <sheetProtection>, <headerFooter>)', () => {
        const wb = openWorkbook(
            loadFixture('excel-native/worksheet/protection-header-footer.xlsx'),
        );

        expect(wb.parts.workbook.bookViews).toHaveLength(1);
        expect(wb.parts.workbook.bookViews[0]?.windowWidth).toBeGreaterThan(0);
        expect(wb.parts.workbook.calcPr?.calcId).toBe(191029);

        const ws = wb.worksheetAt(0)?.parts.worksheet;
        expect(ws?.sheetProtection).toMatchObject({
            password: undefined,
            algorithmName: 'SHA-512',
            spinCount: 100000,
            sheet: true,
            objects: true,
            scenarios: true,
            formatCells: false,
        });
        expect(ws?.sheetProtection?.hashValue).toBeTruthy();
        expect(ws?.sheetProtection?.saltValue).toBeTruthy();
        expect(ws?.headerFooter).toEqual({
            differentOddEven: undefined,
            differentFirst: undefined,
            scaleWithDoc: undefined,
            alignWithMargins: undefined,
            oddHeader: '&LConfidential&CMonthly Report',
            oddFooter: '&RPage &P of &N',
            evenHeader: undefined,
            evenFooter: undefined,
            firstHeader: undefined,
            firstFooter: undefined,
        });
    });

    it('reads print-breaks-and-ranges.xlsx and legacyDrawing on excel-native/tables/comments-and-totals.xlsx', () => {
        const wb = openWorkbook(
            loadFixture('excel-resaved/worksheet/print-breaks-and-ranges.xlsx'),
        );
        const ws = wb.worksheetAt(0)?.parts.worksheet;

        expect(ws?.protectedRanges).toMatchObject([
            { sqref: 'A1:B4', name: 'EditableArea', securityDescriptors: [] },
        ]);
        expect(ws?.sortState).toMatchObject({
            ref: 'A2:A4',
            sortConditions: [{ ref: 'A2:A4', descending: true }],
        });
        expect(ws?.phoneticPr).toEqual({
            fontId: 18,
            type: 'noConversion',
            alignment: undefined,
        });
        expect(ws?.printOptions).toEqual({
            horizontalCentered: true,
            verticalCentered: true,
            headings: true,
            gridLines: true,
            gridLinesSet: undefined,
        });
        expect(ws?.rowBreaks).toEqual({
            count: 1,
            manualBreakCount: 1,
            brk: [{ id: 2, min: undefined, max: 16383, man: true, pt: undefined }],
        });
        expect(ws?.colBreaks).toEqual({
            count: 1,
            manualBreakCount: 1,
            brk: [{ id: 1, min: undefined, max: 1048575, man: true, pt: undefined }],
        });
        expect(ws?.ignoredErrors).toMatchObject([
            { sqref: 'A2', numberStoredAsText: true, evalError: undefined },
        ]);

        const commentsWb = openWorkbook(
            loadFixture('excel-native/tables/comments-and-totals.xlsx'),
        );
        expect(commentsWb.worksheetAt(0)?.parts.worksheet.legacyDrawing).toEqual({ rId: 'rId1' });
    });

    it('reads structure-protection.xlsx (<fileVersion> and SHA-512 <workbookProtection>)', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/structure-protection.xlsx'));

        expect(wb.parts.workbook.fileVersion).toEqual({
            appName: 'xl',
            lastEdited: '7',
            lowestEdited: '7',
            rupBuild: '11129',
            codeName: undefined,
        });
        expect(wb.parts.workbook.workbookProtection).toMatchObject({
            workbookPassword: undefined,
            workbookAlgorithmName: 'SHA-512',
            workbookSpinCount: 100000,
            lockStructure: true,
            lockWindows: undefined,
        });
        expect(wb.parts.workbook.workbookProtection?.workbookHashValue).toBeTruthy();
        expect(wb.parts.workbook.workbookProtection?.workbookSaltValue).toBeTruthy();
    });

    it('reads dynamic-array-metadata.xlsx (xl/metadata.xml XLDAPR dynamic array & cell cm)', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/dynamic-array-metadata.xlsx'));
        const sheet = wb.worksheetAt(0);
        const meta = wb.parts.metadata();

        expect(sheet?.cell('C1').partModel).toMatchObject({
            cm: 1,
            f: { t: 'array', ref: 'C1:C3', text: '_xlfn.SEQUENCE(3,1)' },
        });
        expect(sheet?.cell('C1').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.SEQUENCE(3,1)',
            isMaster: true,
            masterRef: 'C1',
            isDynamic: true,
        });
        expect(sheet?.cell('C2').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.SEQUENCE(3,1)',
            isMaster: false,
            masterRef: 'C1',
            isDynamic: true,
            partModel: undefined,
        });
        expect(sheet?.range('C1:C3').values()).toEqual([[1], [2], [3]]);

        expect(meta?.path).toBe('/xl/metadata.xml');
        expect(meta?.metadataTypes).toMatchObject([
            {
                name: 'XLDAPR',
                minSupportedVersion: 120000,
                copy: true,
                pasteAll: true,
                cellMeta: true,
            },
        ]);
        expect(meta?.futureMetadata).toEqual([
            {
                name: 'XLDAPR',
                count: 1,
                bk: [
                    {
                        extLst: [
                            {
                                type: 'dynamicArrayProperties',
                                uri: '{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}',
                                fDynamic: true,
                                fCollapsed: false,
                                extLst: [],
                            },
                        ],
                    },
                ],
                extLst: [],
            },
        ]);
        expect(meta?.extLst).toEqual([]);
        expect(meta?.cellMetadata).toEqual([{ rc: [{ t: 1, v: 0 }] }]);
        expect(meta?.xmlDocument().root.name).toBe('metadata');

        const calcChain = wb.parts.calcChain();
        expect(calcChain?.path).toBe('/xl/calcChain.xml');
        expect(calcChain?.c).toEqual([
            { r: 'C1', ref: undefined, i: 1, s: undefined, l: true, t: undefined, a: true },
        ]);
        expect(calcChain?.xmlDocument().root.name).toBe('calcChain');

        const formulasWb = openWorkbook(loadFixture('excel-native/worksheet/formulas.xlsx'));
        expect(formulasWb.parts.calcChain()?.c).toHaveLength(11);
        expect(formulasWb.parts.calcChain()?.c[0]).toMatchObject({
            r: 'D1',
            i: 1,
            l: true,
            a: true,
        });
    });

    it('reads document-properties.xlsx (core.xml & app.xml) and excel-resaved/workbook/custom-properties.xlsx (custom.xml)', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/document-properties.xlsx'));
        const core = wb.parts.coreProperties();

        expect(core?.path).toBe('/docProps/core.xml');
        expect(core).toMatchObject({
            title: 'Quarterly Report',
            subject: 'Finance',
            creator: 'fixture',
            keywords: 'xlsx, inspector',
            description: 'Sample description',
            lastModifiedBy: 'fixture',
            category: 'Reports',
        });
        expect(core?.modified).toMatch(/^\d{4}-\d{2}-\d{2}T/);
        expect(core?.xmlDocument().root.name).toBe('coreProperties');

        const app = wb.parts.extendedProperties();
        expect(app?.path).toBe('/docProps/app.xml');
        expect(app).toMatchObject({
            Application: 'Microsoft Macintosh Excel',
            AppVersion: '16.0300',
            DocSecurity: 0,
            ScaleCrop: false,
            Manager: 'Alice',
            Company: 'Acme Corp',
            LinksUpToDate: false,
            SharedDoc: false,
            HyperlinksChanged: false,
            Template: undefined,
            HeadingPairs: {
                type: 'vector',
                baseType: 'variant',
                size: 2,
                items: [
                    { type: 'variant', value: { type: 'lpstr', value: '工作表' } },
                    { type: 'variant', value: { type: 'i4', value: 1 } },
                ],
            },
            TitlesOfParts: {
                type: 'vector',
                baseType: 'lpstr',
                size: 1,
                items: [{ type: 'lpstr', value: 'Sheet1' }],
            },
        });
        expect(app?.xmlDocument().root.name).toBe('Properties');
        expect(wb.parts.customProperties()).toBeUndefined();

        const customWb = openWorkbook(loadFixture('excel-resaved/workbook/custom-properties.xlsx'));
        const custom = customWb.parts.customProperties();
        expect(custom?.path).toBe('/docProps/custom.xml');
        expect(custom?.properties).toEqual([
            {
                fmtid: '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}',
                pid: 2,
                name: 'Department',
                linkTarget: undefined,
                value: { type: 'lpwstr', value: 'Engineering' },
            },
            {
                fmtid: '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}',
                pid: 3,
                name: 'BuildNumber',
                linkTarget: undefined,
                value: { type: 'i4', value: 42 },
            },
            {
                fmtid: '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}',
                pid: 4,
                name: 'Score',
                linkTarget: undefined,
                value: { type: 'r8', value: 98.5 },
            },
            {
                fmtid: '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}',
                pid: 5,
                name: 'Reviewed',
                linkTarget: undefined,
                value: { type: 'bool', value: true },
            },
            {
                fmtid: '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}',
                pid: 6,
                name: 'ReviewDate',
                linkTarget: undefined,
                value: { type: 'filetime', value: '2026-06-15T12:00:00Z' },
            },
        ]);
        expect(custom?.xmlDocument().root.name).toBe('Properties');
    });

    it('读取外部工作簿的主路径与替代路径引用，移除替代声明不影响缓存', () => {
        const bytes = loadFixture('excel-native/workbook/external-links.xlsx');
        const wb = openWorkbook(bytes);

        expect(wb.parts.workbook.externalReferences).toEqual([{ rId: 'rId2' }]);
        const links = wb.parts.externalLinks();
        expect(links).toHaveLength(1);

        const link = links[0];
        assert.isDefined(link);
        expect(link.path).toBe('/xl/externalLinks/externalLink1.xml');
        expect(link.ddeLink).toBeUndefined();
        expect(link.oleLink).toBeUndefined();
        const book = link.externalBook;
        assert.isDefined(book);
        expect(book).toStrictEqual({
            rId: 'rId1',
            alternateUrls: {
                driveId: undefined,
                itemId: undefined,
                absoluteUrl: { rId: 'rId2' },
                relativeUrl: undefined,
            },
            sheetNames: [{ val: 'Sheet1' }],
            definedNames: [
                { name: 'ExternalRate', refersTo: "='Sheet1'!$A$1", sheetId: undefined },
            ],
            sheetDataSet: [
                {
                    sheetId: 0,
                    refreshError: undefined,
                    rows: [
                        {
                            r: 1,
                            cells: [
                                { r: 'A1', t: undefined, vm: undefined, v: '123.5' },
                                { r: 'B1', t: 'str', vm: undefined, v: 'SourceText' },
                                { r: 'C1', t: 'b', vm: undefined, v: '1' },
                            ],
                        },
                    ],
                },
            ],
        });
        expect(link.rawPart.relationship(book.rId)).toMatchObject({
            target: 'extsource.xlsx',
            targetMode: 'External',
        });
        assert.isDefined(book.alternateUrls);
        assert.isDefined(book.alternateUrls.absoluteUrl);
        expect(link.rawPart.relationship(book.alternateUrls.absoluteUrl.rId)?.target).toBe(
            '/fixture/extsource.xlsx',
        );
        expect(link.xmlDocument().root.name).toBe('externalLink');

        const files = unzipSync(bytes);
        const key = 'xl/externalLinks/externalLink1.xml';
        const xml = files[key];
        assert.isDefined(xml);
        files[key] = strToU8(
            strFromU8(xml).replace(/<xxl21:alternateUrls>.*?<\/xxl21:alternateUrls>/s, ''),
        );
        const [control] = openWorkbook(zipSync(files)).parts.externalLinks();
        expect(control?.rawPart.relationship('rId2')?.target).toBe('/fixture/extsource.xlsx');
        expect(control?.externalBook).toStrictEqual({ ...book, alternateUrls: undefined });
    });

    it('reads chart-sheet.xlsx and excel-native/workbook/sheets-and-chart-tabs.xlsx (Chartsheet facade & activeSheet)', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/chart-sheet.xlsx'));
        const charts = wb.chartsheets();
        expect(charts).toHaveLength(1);

        const cs = charts[0];
        expect(cs?.kind).toBe('chartsheet');
        expect(cs?.parts.chartsheet.path).toBe('/xl/chartsheets/sheet1.xml');
        expect(cs?.parts.chartsheet.sheetPr).toEqual({
            published: undefined,
            codeName: undefined,
            tabColor: undefined,
        });
        expect(cs?.parts.chartsheet.sheetViews).toEqual([
            { tabSelected: true, zoomScale: 137, workbookViewId: 0, zoomToFit: true, extLst: [] },
        ]);
        expect(cs?.parts.chartsheet.pageMargins).toEqual({
            left: 0.7,
            right: 0.7,
            top: 0.75,
            bottom: 0.75,
            header: 0.3,
            footer: 0.3,
        });
        expect(cs?.parts.chartsheet.pageSetup).toMatchObject({
            paperSize: 9,
            orientation: 'landscape',
            blackAndWhite: true,
            draft: true,
            horizontalDpi: 0,
            verticalDpi: 0,
        });
        expect(cs?.parts.chartsheet.headerFooter).toMatchObject({
            oddHeader: '&CChart Header',
            oddFooter: undefined,
        });
        expect(cs?.parts.chartsheet.drawing).toEqual({ rId: 'rId1' });
        expect(cs?.xmlDocument().root.name).toBe('chartsheet');

        const baseWb = openWorkbook(
            loadFixture('excel-native/workbook/sheets-and-chart-tabs.xlsx'),
        );
        expect(baseWb.tabs).toEqual([
            { tabIndex: 0, kind: 'worksheet', name: 'Summary', sheetId: 1, state: 'visible' },
            { tabIndex: 1, kind: 'worksheet', name: 'HiddenSheet', sheetId: 2, state: 'hidden' },
            { tabIndex: 2, kind: 'chartsheet', name: 'ChartTab', sheetId: 4, state: 'visible' },
            {
                tabIndex: 3,
                kind: 'worksheet',
                name: 'VeryHiddenSheet',
                sheetId: 3,
                state: 'veryHidden',
            },
        ]);
        expect(baseWb.worksheetNames).toEqual(['Summary', 'HiddenSheet', 'VeryHiddenSheet']);
        expect(baseWb.chartsheetNames).toEqual(['ChartTab']);
        // activeTab="2" points to ChartTab (chartsheet), NOT VeryHiddenSheet!
        const active = baseWb.activeSheet();
        expect(active?.kind).toBe('chartsheet');
        expect(active?.name).toBe('ChartTab');
        expect(active?.tabIndex).toBe(2);
        expect(baseWb.chartsheet('charttab')).toBe(active);
        expect(baseWb.sheet('charttab')).toBe(active);
        expect(baseWb.worksheet('charttab')).toBeUndefined();
        expect(baseWb.worksheet('summary')?.tabIndex).toBe(0);
        expect(baseWb.worksheetAt(2)?.name).toBe('VeryHiddenSheet');
        expect(baseWb.chartsheets()[0]?.parts.chartsheet.drawing).toEqual({ rId: 'rId1' });
    });

    it('按 GUID 忽略大小写关联作者、提及和省略 ref 的回复，保留原始拼写', () => {
        const files = unzipSync(loadFixture('excel-resaved/worksheet/threaded-comments.xlsx'));
        const tc = 'xl/threadedComments/threadedComment1.xml';
        const people = 'xl/persons/person.xml';
        const commentsXml = files[tc];
        const personsXml = files[people];
        assert.isDefined(commentsXml);
        assert.isDefined(personsXml);
        const author = '{4a73a60b-eafa-41cf-baf3-b061059d7a5c}';
        const root = '{aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa}';
        const picker = '{0689de24-6cf1-fd48-8234-8de880f73b83}';
        files[people] = strToU8(
            strFromU8(personsXml).replace('{11111111-1111-1111-1111-111111111111}', author),
        );
        files[tc] = strToU8(
            strFromU8(commentsXml)
                .replaceAll('{11111111-1111-1111-1111-111111111111}', author.toUpperCase())
                .replace(root.toUpperCase(), root)
                .replace(picker.toUpperCase(), picker)
                .replace('ref="A1" dT="2026-06-15T10:05:00.00"', 'dT="2026-06-15T10:05:00.00"'),
        );

        const wb = openWorkbook(zipSync(files));
        const ws = wb.worksheetAt(0);
        expect(ws?.parts.threadedComments()?.threadedComments[0]?.id).toBe(root);
        expect(ws?.cell('A1').threadedComments()).toMatchObject([
            {
                id: root,
                text: 'Please check @Bob',
                author: { id: author, displayName: 'Alice' },
                mentions: [{ person: { id: picker.toUpperCase(), displayName: 'Bob' } }],
            },
            { ref: undefined, parentId: root.toUpperCase(), text: 'Looks good!' },
        ]);
        expect(wb.diagnostics()).toEqual([]);
    });

    it('reads threaded-comments.xlsx (xl/persons/person.xml & xl/threadedComments/threadedComment1.xml)', () => {
        const wb = openWorkbook(loadFixture('excel-resaved/worksheet/threaded-comments.xlsx'));
        const persons = wb.parts.persons();
        expect(persons?.path).toBe('/xl/persons/person.xml');
        expect(persons?.persons).toHaveLength(3);
        expect(persons?.persons).toEqual(
            expect.arrayContaining([
                {
                    displayName: 'Alice',
                    id: '{11111111-1111-1111-1111-111111111111}',
                    userId: 'alice@example.com',
                    providerId: 'None',
                },
                {
                    displayName: 'Bob',
                    id: '{22222222-2222-2222-2222-222222222222}',
                    userId: 'bob@example.com',
                    providerId: 'None',
                },
            ]),
        );
        const peoplePickerBob = persons?.persons.find((p) => p.providerId === 'PeoplePicker');
        expect(peoplePickerBob?.displayName).toBe('Bob');
        expect(persons?.xmlDocument().root.name).toBe('personList');

        const tcSheet = wb.worksheetAt(0);
        expect(tcSheet?.comments()).toMatchObject([
            {
                ref: 'A1',
                author: 'tc={AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}',
                partModel: { uid: '{00000000-0006-0000-0000-000001000000}' },
            },
            {
                ref: 'B2',
                author: 'tc={DDDDDDDD-DDDD-DDDD-DDDD-DDDDDDDDDDDD}',
                partModel: { uid: '{00000000-0006-0000-0000-000002000000}' },
            },
        ]);
        const tc = tcSheet?.parts.threadedComments();
        expect(tcSheet?.threadedComments()).toHaveLength(3);
        expect(
            tcSheet
                ?.cell('A1')
                .threadedComments()
                .map((t) => [t.author?.displayName, t.text]),
        ).toEqual([
            ['Alice', 'Please check @Bob'],
            ['Bob', 'Looks good!'],
        ]);
        expect(tcSheet?.cell('A1').threadedComments()[0]?.mentions[0]?.person?.displayName).toBe(
            'Bob',
        );
        expect(tc?.path).toBe('/xl/threadedComments/threadedComment1.xml');
        expect(tc?.threadedComments).toEqual([
            {
                ref: 'A1',
                dT: '2026-06-15T10:00:00.00',
                personId: '{11111111-1111-1111-1111-111111111111}',
                id: '{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}',
                parentId: undefined,
                done: undefined,
                text: 'Please check @Bob',
                mentions: [
                    {
                        mentionpersonId: peoplePickerBob?.id ?? '',
                        mentionId: '{CCCCCCCC-CCCC-CCCC-CCCC-CCCCCCCCCCCC}',
                        startIndex: 13,
                        length: 4,
                    },
                ],
            },
            {
                ref: 'A1',
                dT: '2026-06-15T10:05:00.00',
                personId: '{22222222-2222-2222-2222-222222222222}',
                id: '{BBBBBBBB-BBBB-BBBB-BBBB-BBBBBBBBBBBB}',
                parentId: '{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}',
                done: undefined,
                text: 'Looks good!',
                mentions: [],
            },
            {
                ref: 'B2',
                dT: '2026-06-15T11:00:00.00',
                personId: '{11111111-1111-1111-1111-111111111111}',
                id: '{DDDDDDDD-DDDD-DDDD-DDDD-DDDDDDDDDDDD}',
                parentId: undefined,
                done: true,
                text: 'Resolved thread',
                mentions: [],
            },
        ]);
        expect(tc?.xmlDocument().root.name).toBe('ThreadedComments');
    });

    it('打开工作簿和读取原始色号时不加载主题，解析主题色时才校验线宽', () => {
        const files = unzipSync(loadFixture('synthetic/styles/theme-version.xlsx'));
        const key = 'xl/theme/theme1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace('<a:ln w="12700"', '<a:ln w="-1"'));
        const wb = openWorkbook(zipSync(files));
        const color = wb.worksheet('Style')?.cell('A5').style()?.font?.color;
        expect(color?.partModel.theme).toBe(4);
        const error = expect.objectContaining({
            code: 'INVALID_THEME',
            path: '/xl/theme/theme1.xml',
        });
        expect(() => color?.rgb).toThrowError(error);
        expect(() => wb.parts.theme()).toThrowError(error);
    });

    it('Excel 重存保留四项主题效果样式，效果图占用独立位置', () => {
        const wb = openWorkbook(loadFixture('excel-resaved/workbook/theme-effects.xlsx'));
        const theme = wb.parts.theme();
        const styles = theme?.themeElements.fmtScheme.effectStyleLst;
        expect(styles).toMatchObject([
            {
                type: 'effectLst',
                effectLst: {
                    glow: { rad: 57150, color: { type: 'srgbClr', val: '0C2238' } },
                    softEdge: { rad: 31750 },
                },
            },
            { type: 'effectDag' },
            {
                type: 'effectLst',
                effectLst: {
                    outerShdw: {
                        blurRad: 57150,
                        dist: 19050,
                        color: { transforms: [{ type: 'alpha', val: 63000 }] },
                    },
                },
            },
            {
                type: 'effectLst',
                effectLst: { glow: undefined, outerShdw: undefined, softEdge: undefined },
            },
        ]);
        const graph = theme
            ?.xmlDocument()
            .root.child('themeElements')
            ?.child('fmtScheme')
            ?.child('effectStyleLst')
            ?.children()[1]
            ?.child('effectDag');
        expect(graph?.child('effect')?.attr('ref')).toBe('fillLine');
        expect(wb.parts.theme()).toBe(theme);
    });

    it('含三维属性的主题样式保留外阴影与重复位置', () => {
        const wb = openWorkbook(loadFixture('excel-resaved/styles/theme-version-124226.xlsx'));
        const styles = wb.parts.theme()?.themeElements.fmtScheme.effectStyleLst;
        expect(
            styles?.map((s) => (s.type === 'effectLst' ? s.effectLst.outerShdw?.dist : undefined)),
        ).toEqual([20000, 23000, 23000]);
        expect(styles?.[2]?.sp3d?.bevelT).toStrictEqual({ w: 63500, h: 25400, prst: undefined });
        expect(styles?.[2]?.scene3d).toMatchObject({
            camera: { prst: 'orthographicFront', rot: { lat: 0, lon: 0, rev: 0 } },
            lightRig: { rig: 'threePt', dir: 't', rot: { lat: 0, lon: 0, rev: 1200000 } },
        });
    });

    it('首次读取主题或解析主题色才拒绝无效果声明的样式', () => {
        const files = unzipSync(loadFixture('excel-resaved/styles/theme-version-124226.xlsx'));
        const part = 'xl/theme/theme1.xml';
        const xml = strFromU8(files[part] ?? new Uint8Array());
        files[part] = strToU8(
            xml.replace(/<a:effectStyle>.*?<\/a:effectStyle>/s, '<a:effectStyle/>'),
        );
        const wb = openWorkbook(zipSync(files));
        const color = wb.worksheet('Style')?.cell('A5').style()?.font?.color;
        expect(color?.partModel.theme).toBe(4);
        const error = expect.objectContaining({
            code: 'INVALID_THEME',
            path: '/xl/theme/theme1.xml',
        });
        expect(() => color?.rgb).toThrowError(error);
        expect(() => wb.parts.theme()).toThrowError(error);
    });

    it('按文档顺序读取 Crop 主题线宽与两组填充', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/theme-crop.xlsx'));
        const fmt = wb.parts.theme()?.themeElements.fmtScheme;
        expect(fmt?.name).toBe('Crop');
        expect(fmt?.lnStyleLst[1]?.join).toBeUndefined();
        expect(fmt?.lnStyleLst.map((line) => line.w)).toEqual([6350, 34925, 19050]);
        expect(fmt?.lnStyleLst[1]).toMatchObject({
            cap: 'flat',
            cmpd: 'sng',
            algn: 'in',
            dash: { type: 'prstDash', val: 'solid' },
            fill: { type: 'solidFill', color: { type: 'schemeClr', val: 'phClr' } },
        });
        expect(fmt?.fillStyleLst.map((item) => item.type)).toEqual([
            'solidFill',
            'gradFill',
            'gradFill',
        ]);
        expect(fmt?.bgFillStyleLst.map((item) => item.type)).toEqual([
            'solidFill',
            'solidFill',
            'gradFill',
        ]);
        expect(fmt?.bgFillStyleLst[1]).toMatchObject({
            color: {
                transforms: [
                    { type: 'tint', val: 95000 },
                    { type: 'satMod', val: 170000 },
                ],
            },
        });
    });

    it('分别读取主题名称、主题家族与单独替换的字体方案', () => {
        const load = (file: string) =>
            openWorkbook(loadFixture(`excel-native/workbook/${file}.xlsx`)).parts.theme();
        const office = load('sheets-and-chart-tabs');
        expect(office?.name).toBe('Office 主题\u200b\u200b');
        expect(office?.extLst[0]).toMatchObject({ type: 'themeFamily', name: 'Office Theme' });

        const facet = load('theme-facet-arial');
        expect(facet?.themeElements.fontScheme.name).toBe('Arial');
        expect(facet?.extLst).toEqual([
            {
                type: 'themeFamily',
                uri: '{05A4C25C-085E-4340-85A3-A5531E510DB2}',
                name: 'Facet',
                id: '{C0C680CD-088A-49FC-A102-D699147F32B2}',
                vid: '{CFBC31BA-B70F-4F30-BCAA-4F3011E16C4D}',
                extLst: [],
            },
        ]);
    });

    it('reads xl/theme/theme1.xml via Workbook.parts.theme() on real Excel fixture', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/sheets-and-chart-tabs.xlsx'));
        const theme = wb.parts.theme();

        expect(theme?.path).toBe('/xl/theme/theme1.xml');
        expect(theme?.themeElements.clrScheme.name).toBe('Office');
        expect(theme?.themeElements.clrScheme.dk1).toEqual({
            type: 'sysClr',
            val: 'windowText',
            lastClr: '000000',
            transforms: [],
        });
        expect(theme?.themeElements.clrScheme.lt1).toEqual({
            type: 'sysClr',
            val: 'window',
            lastClr: 'FFFFFF',
            transforms: [],
        });
        expect(theme?.themeElements.clrScheme.accent1).toEqual({
            type: 'srgbClr',
            val: '156082',
            transforms: [],
        });
        expect(theme?.themeElements.fontScheme.name).toBe('Office');
        expect(theme?.themeElements.fontScheme.majorFont.latin).toEqual({
            typeface: 'Aptos Display',
            panose: '02110004020202020204',
            pitchFamily: undefined,
            charset: undefined,
        });
        expect(theme?.themeElements.fontScheme.minorFont.latin.typeface).toBe('Aptos Narrow');
        expect(
            theme?.themeElements.fontScheme.minorFont.fonts.find((f) => f.script === 'Hans'),
        ).toEqual({ script: 'Hans', typeface: '等线' });
        const fmt = theme?.themeElements.fmtScheme;
        expect(fmt?.name).toBe('Office');
        expect(fmt?.lnStyleLst[1]?.join).toEqual({ type: 'miter', lim: 800000 });
        expect(fmt?.lnStyleLst.map((line) => line.w)).toEqual([12700, 19050, 25400]);
        expect(fmt?.fillStyleLst[1]).toMatchObject({
            type: 'gradFill',
            stops: [
                {
                    pos: 0,
                    color: {
                        val: 'phClr',
                        transforms: [
                            { type: 'lumMod', val: 110000 },
                            { type: 'satMod', val: 105000 },
                            { type: 'tint', val: 67000 },
                        ],
                    },
                },
                { pos: 50000 },
                { pos: 100000 },
            ],
        });
        expect(fmt?.effectStyleLst).toMatchObject([
            { type: 'effectLst', effectLst: { outerShdw: undefined } },
            { type: 'effectLst', effectLst: { outerShdw: undefined } },
            { type: 'effectLst', effectLst: { outerShdw: { dist: 19050 } } },
        ]);
        expect(theme?.xmlDocument().root.name).toBe('theme');
        expect(wb.parts.theme()).toBe(theme);

        const cs = wb.chartsheet('ChartTab');
        expect(cs).toBeDefined();
        if (cs) {
            const csDrawing = cs.parts.drawing();
            expect(csDrawing.path).toBe('/xl/drawings/drawing1.xml');
            expect(csDrawing.anchors).toHaveLength(1);
            expect(csDrawing.anchors[0]).toMatchObject({
                type: 'absoluteAnchor',
                pos: { x: 0, y: 0 },
                object: {
                    type: 'graphicFrame',
                    cNvPr: { id: 2 },
                    graphic: { chartRId: 'rId1' },
                },
            });
            const csCharts = cs.parts.charts();
            expect(csCharts).toHaveLength(1);
            expect(csCharts[0]?.path).toBe('/xl/charts/chart1.xml');
            expect(csCharts[0]?.chart.plotArea.charts[0]?.type).toBe('barChart');
            expect(csCharts[0]?.chart.plotArea.axes).toHaveLength(2);
            expect(csCharts[0]?.xmlDocument().root.name).toBe('chartSpace');
        }
    });

    it('supports Workbook-level Facade lookups on XLSX fixtures (definedName, table, person)', () => {
        const dnWb = openWorkbook(loadFixture('excel-native/workbook/defined-names.xlsx'));
        expect(dnWb.definedName('salestotal')?.text).toBe('Data!$A$2:$A$3');
        expect(dnWb.definedName('localrate', { sheet: 'data', localOnly: true })?.text).toBe(
            '0.15',
        );
        expect(dnWb.definedName('salestotal', { sheet: 'data' })?.text).toBe('Data!$A$2:$A$3');
        expect(dnWb.definedNames({ sheet: 'DATA' }).map((dn) => dn.name)).toEqual([
            'LocalRate',
            'HiddenConst',
            'SalesTotal',
        ]);

        const tblExcelWb = openWorkbook(
            loadFixture('excel-native/tables/comments-and-totals.xlsx'),
        );
        const tblHit = tblExcelWb.table('orderstable');
        expect(tblHit?.worksheet).toBe(tblExcelWb.worksheetAt(0));
        expect(tblHit?.displayName).toBe('OrdersTable');
        expect(tblExcelWb.tables()).toHaveLength(1);

        const tcExcelWb = openWorkbook(
            loadFixture('excel-resaved/worksheet/threaded-comments.xlsx'),
        );
        expect(tcExcelWb.person('{11111111-1111-1111-1111-111111111111}')?.displayName).toBe(
            'Alice',
        );
    });

    it('区分连接线的两端、默认尺寸省略和显式中等尺寸', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/line-ends.xlsx'));
        const anchors = wb.worksheetAt(0)?.parts.drawing()?.anchors;
        const lines = anchors?.flatMap((entry) => {
            const { object } = directAnchor(entry);
            return object.type === 'cxnSp' ? [object.spPr.ln] : [];
        });
        expect(lines).toHaveLength(4);
        expect(lines?.[0]).toMatchObject({
            headEnd: { type: 'triangle', w: 'lg', len: 'sm' },
            tailEnd: { type: 'oval', w: 'sm', len: 'lg' },
        });
        expect(lines?.[1]).toMatchObject({
            headEnd: { type: 'arrow', w: undefined, len: undefined },
            tailEnd: { type: 'stealth', w: undefined, len: undefined },
        });
        expect(lines?.[2]).toMatchObject({
            headEnd: undefined,
            tailEnd: { type: 'diamond', w: 'med', len: 'med' },
        });
        expect(lines?.[3]).toBeUndefined();
    });

    it('保留形状的大小写、字高和突出显示颜色，不改写文字', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/text-highlights.xlsx'));
        const expected = [
            { cap: 'small', normalizeH: true, highlight: { type: 'srgbClr', val: 'F1CE3D' } },
            { cap: 'all', normalizeH: false, highlight: { type: 'schemeClr', val: 'accent3' } },
            { cap: 'none', normalizeH: undefined, highlight: undefined },
        ];
        for (const [index, style] of expected.entries()) {
            const obj = directAnchor(wb.worksheetAt(index)?.parts.drawing()?.anchors[0]).object;
            if (obj.type !== 'sp') expect.unreachable();
            const paragraph = obj.txBody?.paragraphs[0];
            expect(paragraph?.runs[0]).toMatchObject({ type: 'r', t: 'Hello Drawing', rPr: style });
            expect(paragraph?.endParaRPr).toMatchObject(style);
        }
    });

    it('分别保留字符轮廓、文字填充和下划线颜色', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/text-underline.xlsx'));
        const obj = directAnchor(wb.worksheetAt(0)?.parts.drawing()?.anchors[0]).object;
        if (obj.type !== 'sp') expect.unreachable();
        const p = obj.txBody?.paragraphs[0];
        for (const pr of [p?.runs[0]?.rPr, p?.endParaRPr]) {
            expect(pr).toMatchObject({
                kumimoji: false,
                noProof: false,
                dirty: false,
                ln: {
                    w: 19050,
                    fill: { type: 'solidFill', color: { type: 'schemeClr', val: 'tx1' } },
                },
                fill: { type: 'solidFill', color: { type: 'srgbClr', val: 'FFFFFF' } },
                u: 'sng',
                underlineLine: { type: 'uLnTx' },
                underlineFill: {
                    type: 'uFill',
                    fill: { type: 'solidFill', color: { type: 'srgbClr', val: '6F23C6' } },
                },
            });
        }
    });

    it('形状缺少下划线填充时按需报告绘图错误及原因', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/text-underline.xlsx'));
        const key = 'xl/drawings/drawing1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace(/<a:uFill>.*?<\/a:uFill>/, '<a:uFill/>'));
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.drawing()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_DRAWING' }),
            }),
        );
    });

    it('形状、图片和连接线分别保留各自的样式引用', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/shape-styles.xlsx'));
        const ref = (idx: number | string, val: string) => ({
            idx,
            color: { type: 'schemeClr', val },
        });
        expect(wb.worksheetAt(0)?.parts.drawing()?.anchors).toMatchObject([
            {
                object: {
                    type: 'sp',
                    style: {
                        lnRef: ref(1, 'accent3'),
                        fillRef: ref(3, 'accent3'),
                        effectRef: ref(2, 'accent3'),
                        fontRef: ref('minor', 'lt1'),
                    },
                },
            },
            { object: { type: 'graphicFrame' } },
            {
                object: {
                    type: 'pic',
                    style: {
                        lnRef: ref(2, 'accent4'),
                        fillRef: ref(1, 'lt1'),
                        effectRef: ref(0, 'accent4'),
                        fontRef: ref('minor', 'dk1'),
                    },
                },
            },
            {
                object: {
                    type: 'cxnSp',
                    style: {
                        lnRef: ref(2, 'accent1'),
                        fillRef: ref(0, 'accent1'),
                        effectRef: ref(1, 'accent1'),
                        fontRef: ref('minor', 'tx1'),
                    },
                },
            },
        ]);
    });

    it('读取 Excel 设置的宽高比锁定，保留取消锁定后的空 picLocks', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/object-locks.xlsx'));
        const drawing = wb.worksheetAt(0)?.parts.drawing();
        expect(drawing?.anchors.map((anchor) => directAnchor(anchor).object)).toMatchObject([
            { type: 'sp', cNvSpPr: { spLocks: { noChangeAspect: true } } },
            {
                type: 'graphicFrame',
                cNvGraphicFramePr: { graphicFrameLocks: { noChangeAspect: true } },
            },
            { type: 'pic', cNvPicPr: { picLocks: { noChangeAspect: undefined } } },
            {
                type: 'cxnSp',
                cNvCxnSpPr: {
                    cxnSpLocks: { noChangeAspect: true },
                    stCxn: undefined,
                    endCxn: undefined,
                },
            },
        ]);
        expect(
            drawing?.anchors.map((anchor) => directAnchor(anchor).clientData.fLocksWithSheet),
        ).toEqual([undefined, undefined, undefined, undefined]);
    });

    it('按需读取缺少连接点索引的端点时，保留绘图路径和错误原因', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/object-locks.xlsx'));
        const part = 'xl/drawings/drawing1.xml';
        const xml = strFromU8(files[part] ?? new Uint8Array());
        files[part] = strToU8(
            xml.replace('</xdr:cNvCxnSpPr>', '<a:endCxn id="2"/></xdr:cNvCxnSpPr>'),
        );
        const sheet = openWorkbook(zipSync(files)).worksheetAt(0);
        expect(() => sheet?.parts.drawing()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({ code: 'INVALID_DRAWING', name: 'DrawingMlError' }),
            }),
        );
    });

    it('图表默认字符大小写声明非法时按需报告图表错误', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/paragraph-defaults.xlsx'));
        const key = 'xl/charts/chart1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace('<a:defRPr', '<a:defRPr cap="ALL"'));
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.charts()).toThrowError(
            expect.objectContaining({
                name: 'DrawingMlError',
                code: 'INVALID_CHART',
                path: '/xl/charts/chart1.xml',
            }),
        );
    });

    it('分别保留 Excel 重存的形状、图表标题、图例和图表区列表样式', () => {
        const parts = openWorkbook(
            loadFixture('excel-resaved/drawing/list-styles.xlsx'),
        ).worksheetAt(0)?.parts;
        const shape = directAnchor(parts?.drawing()?.anchors[0]).object;
        if (shape.type !== 'sp' || !shape.txBody) expect.unreachable();
        expect(shape.txBody.lstStyle).toMatchObject({
            defPPr: { algn: 'r' },
            lvl1pPr: { bullet: { type: 'buChar', char: '*' } },
            lvl2pPr: undefined,
            lvl3pPr: { algn: 'ctr' },
            lvl9pPr: { defRPr: { b: true } },
        });
        expect(shape.txBody.paragraphs[0]?.pPr).toMatchObject({ algn: 'ctr', bullet: undefined });
        expect(drawingTextBodyToPlainText(shape.txBody)).toBe('Hello Drawing');
        const chart = parts?.charts()[0];
        const tx = chart?.chart.title?.tx;
        if (tx?.type !== 'rich') expect.unreachable();
        expect(tx.rich.lstStyle?.lvl2pPr?.algn).toBe('l');
        expect(chart?.chart.legend?.txPr?.lstStyle).toMatchObject({
            lvl4pPr: undefined,
            extLst: [],
        });
        expect(chart?.txPr?.lstStyle).toMatchObject({
            defPPr: undefined,
            lvl9pPr: undefined,
            extLst: [],
        });
    });

    it('图表区与图例的 txPr 保留重存前的级别声明', () => {
        const files = unzipSync(loadFixture('excel-resaved/drawing/list-styles.xlsx'));
        const key = 'xl/charts/chart1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(
            xml.replaceAll('<a:lstStyle/>', '<a:lstStyle><a:lvl2pPr algn="l"/></a:lstStyle>'),
        );
        const chart = openWorkbook(zipSync(files)).worksheetAt(0)?.parts.charts()[0];
        expect(chart?.txPr?.lstStyle?.lvl2pPr?.algn).toBe('l');
        expect(chart?.chart.legend?.txPr?.lstStyle?.lvl2pPr?.algn).toBe('l');
    });

    it('按需读取绘图时拒绝重复的列表级别', () => {
        const files = unzipSync(loadFixture('excel-resaved/drawing/list-styles.xlsx'));
        const key = 'xl/drawings/drawing1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace('lvl3pPr', 'lvl1pPr'));
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.drawing()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: `/${key}`,
                cause: expect.objectContaining({ name: 'DrawingMlError' }),
            }),
        );
    });

    it('按需读取图表时拒绝标题中的第十级列表样式', () => {
        const files = unzipSync(loadFixture('excel-resaved/drawing/list-styles.xlsx'));
        const key = 'xl/charts/chart1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace('lvl2pPr', 'lvl10pPr'));
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.charts()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_CHART',
                path: `/${key}`,
                name: 'DrawingMlError',
            }),
        );
    });

    it('保留原生形状的自动编号、圆点、独立格式及显式取消', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/paragraph-bullets.xlsx'));
        const expected = [
            { bullet: { type: 'buAutoNum', autoNumType: 'arabicPeriod', startAt: 4 } },
            {
                bullet: { type: 'buChar', char: '•' },
                bulletColor: undefined,
                bulletSize: undefined,
                bulletFont: undefined,
            },
            {
                bulletColor: { type: 'buClr', color: { type: 'srgbClr', val: '6F23C6' } },
                bulletSize: { type: 'buSzPct', val: 125000 },
                bulletFont: {
                    type: 'buFont',
                    font: {
                        typeface: 'Arial',
                        panose: '020B0604020202020204',
                        pitchFamily: 34,
                        charset: 0,
                    },
                },
                bullet: { type: 'buChar', char: '•' },
            },
            { bullet: { type: 'buNone' } },
        ];
        for (const [i, style] of expected.entries()) {
            const obj = directAnchor(wb.worksheetAt(i)?.parts.drawing()?.anchors[0]).object;
            if (obj.type !== 'sp') expect.unreachable();
            expect(obj.txBody?.paragraphs[0]?.pPr).toMatchObject(style);
        }
    });

    it('图片项目符号保留所在绘图的图片关系', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/paragraph-bullets.xlsx'));
        const key = 'xl/drawings/drawing2.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(
            xml.replace(
                '<a:buChar char="•"/>',
                '<a:buBlip><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId2"/></a:buBlip>',
            ),
        );
        const obj = directAnchor(
            openWorkbook(zipSync(files)).worksheetAt(1)?.parts.drawing()?.anchors[0],
        ).object;
        if (obj.type !== 'sp') expect.unreachable();
        expect(obj.txBody?.paragraphs[0]?.pPr?.bullet).toMatchObject({
            type: 'buBlip',
            blip: { embed: 'rId2' },
        });
    });

    it('读取绘图时报告项目符号的非法大小', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/paragraph-bullets.xlsx'));
        const key = 'xl/drawings/drawing3.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace('buSzPct val="125000"', 'buSzPct val="100"'));
        const parts = openWorkbook(zipSync(files)).worksheetAt(2)?.parts;
        expect(() => parts?.drawing()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing3.xml',
                cause: expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_DRAWING' }),
            }),
        );
    });

    it('读取图表时报告标题段落缺少编号格式', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/paragraph-defaults.xlsx'));
        const key = 'xl/charts/chart1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace('<a:pPr>', '<a:pPr><a:buAutoNum/>'));
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.charts()).toThrowError(
            expect.objectContaining({
                name: 'DrawingMlError',
                code: 'INVALID_CHART',
                path: '/xl/charts/chart1.xml',
            }),
        );
    });

    it('保留原生形状的拉丁、东亚及符号字体声明，区分省略与显式零', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/text-fonts.xlsx'));
        const expected = [
            {
                latin: {
                    typeface: 'Arial',
                    panose: '020B0604020202020204',
                    pitchFamily: 34,
                    charset: 0,
                },
                ea: {
                    typeface: 'Microsoft YaHei',
                    panose: '020B0503020204020204',
                    pitchFamily: 34,
                    charset: -122,
                },
                sym: { typeface: 'Times New Roman', pitchFamily: 18, charset: 0 },
            },
            {
                latin: {
                    typeface: 'Times New Roman',
                    panose: '02020603050405020304',
                    pitchFamily: 18,
                    charset: 0,
                },
                ea: { typeface: 'MS Gothic', pitchFamily: 49, charset: -128 },
                sym: undefined,
            },
            {
                latin: { typeface: 'Wingdings', panose: undefined, pitchFamily: 2, charset: 2 },
                ea: undefined,
                sym: { typeface: 'Wingdings', panose: undefined, pitchFamily: 2, charset: 2 },
            },
            {
                latin: {
                    typeface: 'PingFang SC',
                    panose: undefined,
                    pitchFamily: undefined,
                    charset: undefined,
                },
                ea: undefined,
                sym: undefined,
            },
        ];
        for (const [index, fonts] of expected.entries()) {
            const obj = directAnchor(wb.worksheetAt(index)?.parts.drawing()?.anchors[0]).object;
            if (obj.type !== 'sp') expect.unreachable();
            const paragraph = obj.txBody?.paragraphs[0];
            expect(paragraph?.runs[0]?.rPr).toMatchObject(fonts);
            expect(paragraph?.endParaRPr).toMatchObject(fonts);
        }
    });

    it('形状字符集越界时按需报告带原因的绘图错误', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/text-fonts.xlsx'));
        const key = 'xl/drawings/drawing1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace('charset="-122"', 'charset="134"'));
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.drawing()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_DRAWING' }),
            }),
        );
    });

    it('图表默认字体的 pitchFamily 超出 xsd:byte 范围时按需报告图表错误', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/paragraph-defaults.xlsx'));
        const key = 'xl/charts/chart1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(
            xml.replace('<a:latin typeface="Arial"', '<a:latin typeface="Arial" pitchFamily="128"'),
        );
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.charts()).toThrowError(
            expect.objectContaining({
                name: 'DrawingMlError',
                code: 'INVALID_CHART',
                path: '/xl/charts/chart1.xml',
            }),
        );
    });

    it('原生形状分别保留固定磅值与倍数间距', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/paragraph-spacing.xlsx'));
        const styles = [
            {
                lnSpc: { type: 'spcPts', val: 1825 },
                spcBef: { type: 'spcPts', val: 675 },
                spcAft: { type: 'spcPts', val: 350 },
            },
            {
                lnSpc: { type: 'spcPct', val: 125000 },
                spcBef: { type: 'spcPct', val: 50000 },
                spcAft: { type: 'spcPct', val: 75000 },
            },
        ];
        for (const [i, style] of styles.entries()) {
            const obj = directAnchor(wb.worksheetAt(i)?.parts.drawing()?.anchors[0]).object;
            if (obj.type !== 'sp') expect.unreachable();
            expect(obj.txBody?.paragraphs[0]?.pPr).toMatchObject(style);
        }
    });

    it('读取原生形状中的缩进与断行声明', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/paragraph-indents.xlsx'));
        const obj = directAnchor(wb.worksheetAt(0)?.parts.drawing()?.anchors[0]).object;
        if (obj.type !== 'sp') expect.unreachable();
        expect(obj.txBody?.paragraphs[0]?.pPr).toMatchObject({
            marL: 228600,
            marR: 114300,
            indent: -57150,
            algn: 'ctr',
            fontAlgn: 'ctr',
            eaLnBrk: false,
            latinLnBrk: undefined,
            hangingPunct: true,
            lnSpc: undefined,
            tabLst: undefined,
        });
    });

    it('在读取绘图时报告缺少间距值的元素', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/paragraph-spacing.xlsx'));
        const key = 'xl/drawings/drawing1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace('<a:spcPts val="1825"/>', '<a:spcPts/>'));
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.drawing()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_DRAWING' }),
            }),
        );
    });

    it('在读取图表时报告标题中的非法制表位', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/paragraph-defaults.xlsx'));
        const key = 'xl/charts/chart1.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(
            xml.replace('<a:pPr>', '<a:pPr><a:tabLst><a:tab algn="bad"/></a:tabLst>'),
        );
        const parts = openWorkbook(zipSync(files)).worksheetAt(0)?.parts;
        expect(() => parts?.charts()).toThrowError(
            expect.objectContaining({
                name: 'DrawingMlError',
                code: 'INVALID_CHART',
                path: '/xl/charts/chart1.xml',
            }),
        );
    });

    it('读取图表、图例、标题的默认字符属性和形状的直接格式', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/paragraph-defaults.xlsx'));
        const parts = wb.worksheetAt(0)?.parts;
        const chart = parts?.charts()[0];
        expect(chart?.txPr?.paragraphs[0]?.pPr?.defRPr).toMatchObject({
            sz: 1400,
            b: true,
            latin: { typeface: 'Arial' },
            ea: { typeface: 'Arial' },
            cs: { typeface: 'Arial' },
        });
        expect(chart?.chart.legend?.txPr?.paragraphs[0]?.pPr?.defRPr).toMatchObject({
            sz: 1600,
            i: true,
            b: undefined,
            latin: undefined,
        });
        const tx = chart?.chart.title?.tx;
        if (tx?.type !== 'rich') expect.unreachable();
        expect(tx.rich.paragraphs[0]?.pPr?.defRPr).toMatchObject({ sz: undefined, b: undefined });
        expect(drawingTextBodyToPlainText(tx.rich)).toBe('Revenue');
        const obj = directAnchor(parts?.drawing()?.anchors[0]).object;
        if (obj.type !== 'sp') expect.unreachable();
        const paragraph = obj.txBody?.paragraphs[0];
        expect(paragraph?.pPr?.defRPr).toBeUndefined();
        expect(paragraph?.runs[0]?.rPr).toMatchObject({
            sz: 1800,
            b: true,
            i: true,
            latin: { typeface: 'Arial' },
            kern: 1100,
            spc: 125,
        });
        expect(paragraph?.endParaRPr).toMatchObject({ kern: 1100, spc: 125 });
    });

    it('形状和图片的点击链接分别引用工作簿内位置和外部网址', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/drawing-hyperlinks.xlsx'));
        const drawing = wb.worksheetAt(0)?.parts.drawing();
        expect(drawing?.anchors).toMatchObject([
            {
                object: {
                    type: 'sp',
                    cNvPr: { name: 'Shape_1', hlinkClick: { rId: 'rId1', tooltip: 'Check A & B' } },
                },
            },
            { object: { type: 'graphicFrame', cNvPr: { hlinkClick: undefined } } },
            {
                object: {
                    type: 'pic',
                    cNvPr: { name: 'Logo', hlinkClick: { rId: 'rId3', tooltip: undefined } },
                },
            },
        ]);
        expect(drawing?.rawPart.relationship('rId1')).toMatchObject({
            target: '#Sheet1!B2',
            targetMode: undefined,
        });
        expect(drawing?.rawPart.relationship('rId3')).toMatchObject({
            target: 'https://example.org/help?from=chart&lang=en',
            targetMode: 'External',
        });
    });

    it('读取工作表及其副本的形状、图表框架和图片创建标识', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/drawing-creation-id.xlsx'));
        const item = (id: number, guid: string) => ({
            object: {
                cNvPr: {
                    id,
                    extLst: [
                        {
                            type: 'creationId',
                            uri: '{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}',
                            id: guid,
                        },
                    ],
                },
            },
        });
        expect(wb.worksheetAt(0)?.parts.drawing()?.anchors).toMatchObject([
            item(2, '{00000000-0008-0000-0000-000002000000}'),
            item(3, '{00000000-0008-0000-0000-000003000000}'),
            item(4, '{00000000-0008-0000-0000-000004000000}'),
        ]);
        expect(wb.worksheetAt(1)?.parts.drawing()?.anchors).toMatchObject([
            item(2, '{6E1F9DFE-B1A0-7E4F-A4E1-51467117F038}'),
            item(3, '{DDD919D5-0FC2-D849-B83A-852DE79899FC}'),
            item(4, '{8A6C215B-9945-3C4A-A1BE-66D7B86D1DED}'),
        ]);
    });

    it('读取文本框的内边距、分栏和三种自动调整模式', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/text-body-layout.xlsx'));
        const props = wb.worksheets().map((sheet) => {
            const obj = directAnchor(sheet.parts.drawing()?.anchors[0]).object;
            if (obj.type !== 'sp') expect.unreachable();
            return obj.txBody?.bodyPr;
        });
        expect(props).toMatchObject([
            {
                vertOverflow: 'clip',
                horzOverflow: 'clip',
                wrap: 'none',
                lIns: 152400,
                tIns: 57150,
                rIns: 0,
                bIns: 76200,
                numCol: 2,
                spcCol: 114300,
                autofit: { type: 'spAutoFit' },
            },
            { lIns: undefined, numCol: undefined, autofit: { type: 'noAutofit' } },
            { autofit: { type: 'normAutofit', fontScale: undefined, lnSpcReduction: undefined } },
        ]);
    });

    it('按图片分别保留灰度、亮度调整、透明色替换和黑白阈值', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/picture-effects.xlsx'));
        const anchors = wb.worksheetAt(0)?.parts.drawing()?.anchors;
        const pictures = anchors?.flatMap((entry) => {
            const { object } = directAnchor(entry);
            return object.type === 'pic' ? [[object.cNvPr.name, object.blipFill.blip]] : [];
        });
        expect(pictures).toMatchObject([
            ['Logo', { effects: [] }],
            [
                'DpiGrid',
                {
                    effects: [
                        { type: 'grayscl' },
                        { type: 'lum', bright: 40000, contrast: -30000 },
                    ],
                    extLst: [{ type: 'useLocalDpi', val: undefined }],
                },
            ],
            [
                'PrintGrid',
                {
                    effects: [
                        {
                            type: 'clrChange',
                            useA: undefined,
                            clrFrom: { type: 'srgbClr', val: '1E2D91', transforms: [] },
                            clrTo: {
                                type: 'srgbClr',
                                val: '1E2D91',
                                transforms: [{ type: 'alpha', val: 0 }],
                            },
                        },
                        { type: 'biLevel', thresh: 50000 },
                    ],
                    extLst: [{ type: 'useLocalDpi', val: false }],
                },
            ],
        ]);
    });

    it('分别保留原图、压缩图和重新插入图片的压缩声明', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/picture-compression.xlsx'));
        const anchors = wb.worksheetAt(0)?.parts.drawing()?.anchors;
        const uri = '{28A0092B-C50C-407E-A947-70E740481C1C}';
        const pictures = anchors?.flatMap((entry) => {
            const { object } = directAnchor(entry);
            return object.type === 'pic' ? [[object.cNvPr.name, object.blipFill.blip]] : [];
        });
        expect(pictures).toMatchObject([
            ['Logo', { embed: 'rId2', cstate: undefined, extLst: [] }],
            [
                'DpiGrid',
                {
                    embed: 'rId3',
                    cstate: 'email',
                    extLst: [{ type: 'useLocalDpi', uri, val: undefined }],
                },
            ],
            [
                'PrintGrid',
                {
                    embed: 'rId4',
                    cstate: 'print',
                    extLst: [{ type: 'useLocalDpi', uri, val: false }],
                },
            ],
        ]);
    });

    it('按需加载绘图或枚举图表时才报告非法图片压缩开关', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/picture-compression.xlsx'));
        const part = 'xl/drawings/drawing1.xml';
        const xml = strFromU8(files[part] ?? new Uint8Array());
        files[part] = strToU8(xml.replace(/(<a14:useLocalDpi[^>]*val=")0"/, '$1invalid"'));
        for (const method of ['drawing', 'charts'] as const) {
            const sheet = openWorkbook(zipSync(files)).worksheetAt(0);
            expect(() => sheet?.parts[method]()).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_DRAWING',
                    path: '/xl/drawings/drawing1.xml',
                    cause: expect.objectContaining({
                        code: 'INVALID_DRAWING',
                        name: 'DrawingMlError',
                    }),
                }),
            );
        }
    });

    it('reads shapes-chart-picture.xlsx (shape with txBody, embedded chart graphicFrame, and embedded PNG pic)', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/shapes-chart-picture.xlsx'));
        const sheet = wb.worksheetAt(0);
        const drawing = sheet?.parts.drawing();

        expect(drawing?.path).toBe('/xl/drawings/drawing1.xml');
        expect(drawing?.anchors).toHaveLength(3);

        const shapeAnchor = drawing?.anchors[0];
        expect(shapeAnchor?.type).toBe('twoCellAnchor');
        if (shapeAnchor?.type === 'twoCellAnchor' && shapeAnchor.object.type === 'sp') {
            expect(shapeAnchor.object.cNvPr).toMatchObject({ id: 2, name: 'Shape_1' });
            expect(shapeAnchor.object.spPr.prstGeom).toEqual({ prst: 'rect', avLst: [] });
            expect(shapeAnchor.object.style?.lnRef.color).toEqual({
                type: 'schemeClr',
                val: 'accent1',
                transforms: [{ type: 'shade', val: 15000 }],
            });
            expect(shapeAnchor.object.txBody).toBeDefined();
            if (shapeAnchor.object.txBody) {
                expect(drawingTextBodyToPlainText(shapeAnchor.object.txBody)).toBe('Hello Drawing');
            }
        }

        const chartAnchor = drawing?.anchors[1];
        expect(chartAnchor?.type).toBe('twoCellAnchor');
        if (chartAnchor?.type === 'twoCellAnchor' && chartAnchor.object.type === 'graphicFrame') {
            expect(chartAnchor.object.graphic.chartRId).toBe('rId1');
            expect(drawing?.rawPart.resolveRel('rId1')?.path).toBe('/xl/charts/chart1.xml');
        }

        const picAnchor = drawing?.anchors[2];
        expect(picAnchor?.type).toBe('twoCellAnchor');
        if (picAnchor?.type === 'twoCellAnchor' && picAnchor.object.type === 'pic') {
            expect(picAnchor.editAs).toBe('oneCell');
            expect(picAnchor.object.cNvPr).toMatchObject({
                id: 4,
                name: 'Logo',
                descr: 'Red Pixel',
            });
            expect(picAnchor.object.blipFill.blip?.embed).toBe('rId2');
            const imgPart = drawing?.rawPart.resolveRel('rId2');
            expect(imgPart?.path).toBe('/xl/media/image1.png');
            expect(imgPart?.contentType).toBe('image/png');
        }
        expect(drawing?.xmlDocument().root.name).toBe('wsDr');

        const charts = sheet?.parts.charts() ?? [];
        expect(charts).toHaveLength(1);
        expect(charts[0]?.path).toBe('/xl/charts/chart1.xml');
        const bar = charts[0]?.chart.plotArea.charts[0];
        expect(bar?.type).toBe('barChart');
        if (bar?.type === 'barChart') {
            expect(bar.barDir).toBe('col');
            expect(bar.grouping).toBe('clustered');
            expect(bar.ser[0]?.cat).toMatchObject({
                type: 'strRef',
                strRef: {
                    f: 'Sheet1!$A$1:$A$2',
                    strCache: {
                        ptCount: 2,
                        pts: [
                            { idx: 0, v: 'Q1' },
                            { idx: 1, v: 'Q2' },
                        ],
                    },
                },
            });
        }
    });

    it('保留 Excel 饼图扇区和对应单点标签共用的标识', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/chart-identifiers.xlsx'));
        const pie = wb.worksheetAt(0)?.parts.charts()[2]?.chart.plotArea.charts[0];
        if (pie?.type !== 'pieChart') expect.unreachable();
        const ser = pie.ser[0];
        const point = ser?.dPts[0];
        const labels = ser?.dLbls?.dLbls;
        expect(point?.explosion).toBe(25);
        const uri = '{C3380CC4-5D6E-409C-BE32-E72D297353CC}';
        const shared = { type: 'uniqueId', uri, val: '{00000000-4561-1A4E-A0C3-EBEE3E8DE59C}' };
        expect(ser?.extLst).toStrictEqual([
            { type: 'uniqueId', uri, val: '{00000004-64B3-ED41-8B0D-3648044EE592}' },
        ]);
        expect(point?.extLst).toStrictEqual([shared]);
        expect(labels?.[0]?.extLst).toMatchObject([
            { type: 'unknown', uri: '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}' },
            shared,
        ]);
        expect(labels?.[1]?.extLst[1]).toStrictEqual({
            ...shared,
            val: '{00000001-4561-1A4E-A0C3-EBEE3E8DE59C}',
        });
    });

    it('读取 Excel 柱形图的引导线开关和样式，保留饼图的空扩展', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/chart-label-leaders.xlsx'));
        const charts = wb.worksheetAt(0)?.parts.charts();
        const bars = charts?.[0]?.chart.plotArea.charts[0];
        const pie = charts?.[2]?.chart.plotArea.charts[0];
        if (bars?.type !== 'barChart' || pie?.type !== 'pieChart') expect.unreachable();
        const uri = '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}';
        expect(bars.ser[0]?.dLbls?.extLst).toStrictEqual([
            { type: 'dataLabels', uri, children: [{ type: 'showLeaderLines', val: false }] },
        ]);
        const labels = bars.ser[1]?.dLbls;
        expect(labels?.showLeaderLines).toBe(false);
        expect(labels?.leaderLines).toBeUndefined();
        expect(labels?.extLst).toMatchObject([
            {
                type: 'dataLabels',
                uri,
                children: [
                    { type: 'showLeaderLines', val: true },
                    {
                        type: 'leaderLines',
                        spPr: {
                            ln: {
                                w: 28575,
                                fill: {
                                    type: 'solidFill',
                                    color: { type: 'srgbClr', val: '174B91' },
                                },
                            },
                        },
                    },
                ],
            },
        ]);
        expect(pie.ser[0]?.dLbls?.showLeaderLines).toBe(false);
        expect(pie.ser[0]?.dLbls?.extLst).toStrictEqual([
            { type: 'dataLabels', uri, children: [] },
        ]);
        expect(pie.dLbls?.extLst).toStrictEqual([]);
    });

    it('保留 Excel 写出的四组样式编号，不为 chartSpace 补直接样式', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/chart-styles.xlsx'));
        const charts = wb.worksheetAt(0)?.parts.charts();
        expect(
            charts?.map(({ style, styleAlternatives }) => [
                style,
                styleAlternatives?.choices[0]?.c14Style,
                styleAlternatives?.fallback?.style,
            ]),
        ).toEqual([
            [undefined, 101, 1],
            [undefined, 112, 12],
            [undefined, 135, 35],
            [undefined, 148, 48],
        ]);
    });

    it('读取曲面图不连续的色带索引和两张线框图的空格式集合', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/chart-surface-bands.xlsx'));
        const plots = wb
            .worksheetAt(0)
            ?.parts.charts()
            .map((part) => part.chart.plotArea.charts[0]);
        const band = (idx: number, val: string) => ({
            idx,
            spPr: { fill: { type: 'solidFill', color: { type: 'srgbClr', val } } },
        });
        expect(plots).toMatchObject([
            {
                type: 'surface3DChart',
                wireframe: false,
                bandFmts: [band(0, '75448C'), band(4, '305C9B')],
            },
            {
                type: 'surfaceChart',
                wireframe: false,
                bandFmts: [band(1, '187A5E'), band(3, 'B93F33')],
            },
            { type: 'surface3DChart', wireframe: true, bandFmts: [] },
            { type: 'surfaceChart', wireframe: true, bandFmts: [] },
        ]);
    });

    it('分别读取柱形图、折线图和散点图的显示单位标签', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/chart-display-units.xlsx'));
        const charts = wb.worksheetAt(0)?.parts.charts();
        function units(chart: number, pos: 'b' | 'l') {
            const axis = charts?.[chart]?.chart.plotArea.axes.find((a) => a.axPos === pos);
            if (axis?.type !== 'valAx') expect.unreachable();
            return axis.dispUnits;
        }
        const label = units(0, 'l')?.dispUnitsLbl;
        expect(label?.layout?.manualLayout).toMatchObject({ xMode: 'edge', yMode: 'edge' });
        if (label?.tx?.type !== 'rich') expect.unreachable();
        expect(drawingTextBodyToPlainText(label.tx.rich)).toBe('Sales (k)');
        expect(label.spPr?.ln).toMatchObject({
            w: 28575,
            fill: { type: 'solidFill', color: { type: 'srgbClr', val: '174B91' } },
        });
        const automatic = units(1, 'l')?.dispUnitsLbl;
        expect(automatic?.tx).toBeUndefined();
        expect(automatic?.txPr?.paragraphs[0]?.endParaRPr?.lang).toBe('zh-CN');
        expect(automatic?.spPr?.ln?.w).toBe(28575);
        expect(units(3, 'b')).toStrictEqual({
            builtInUnit: 'thousands',
            custUnit: undefined,
            dispUnitsLbl: undefined,
        });
        expect(units(3, 'l')).toStrictEqual({
            builtInUnit: undefined,
            custUnit: 2500,
            dispUnitsLbl: { layout: undefined, tx: undefined, spPr: undefined, txPr: undefined },
        });
    });

    it('枚举乱序系列时保留全部图表声明，按 Part 聚合诊断', () => {
        const bytes = loadFixture('excel-native/drawing/charts.xlsx');
        const original = openWorkbook(bytes);
        const charts = original.worksheetAt(0)?.parts.charts();
        expect(charts).toHaveLength(4);
        expect(original.diagnostics()).toStrictEqual([]);

        const files = unzipSync(bytes);
        const bar = 'xl/charts/chart1.xml';
        const line = 'xl/charts/chart2.xml';
        const invert = '<c:invertIfNegative val="0"/>';
        const smooth = '<c:smooth val="0"/>';
        if (!files[bar] || !files[line]) expect.unreachable();
        files[bar] = strToU8(
            strFromU8(files[bar]).replace(invert, '').replace('</c:val>', `</c:val>${invert}`),
        );
        files[line] = strToU8(
            strFromU8(files[line]).replace(smooth, '').replace('<c:cat>', `${smooth}<c:cat>`),
        );

        const wb = openWorkbook(zipSync(files));
        expect(wb.diagnostics()).toStrictEqual([]);
        const parts = wb.worksheetAt(0)?.parts.charts();
        expect(parts?.map((p) => p.chart)).toStrictEqual(charts?.map((p) => p.chart));
        expect(wb.diagnostics()).toStrictEqual(
            [
                [bar, 'invertIfNegative'],
                [line, 'cat'],
                [line, 'val'],
            ].map(([file, element]) => ({
                code: 'OUT_OF_ORDER_ELEMENT',
                path: `/${file}`,
                message: `Out-of-order <c:${element}> in <c:ser> in /${file}`,
                element,
            })),
        );
    });

    it('reads charts.xlsx (4 real Excel charts: barChart, lineChart, pieChart, scatterChart)', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/charts.xlsx'));
        const sheet = wb.worksheetAt(0);
        const charts = sheet?.parts.charts() ?? [];

        expect(charts).toHaveLength(4);
        expect(sheet?.parts.charts()).toBe(charts);

        for (const part of charts) {
            expect(part.chart.extLst).toStrictEqual([
                {
                    type: 'dataDisplayOptions16',
                    uri: '{56B9EC1D-385E-4148-901F-78D8002777C0}',
                    dispNaAsBlank: true,
                },
            ]);
        }

        // Chart 1: Clustered Column with title, bottom legend, and series data labels
        const c1 = charts[0];
        expect(c1?.path).toBe('/xl/charts/chart1.xml');
        expect(c1?.date1904).toBe(false);
        expect(c1?.roundedCorners).toBe(false);
        expect(c1?.style).toBeUndefined();
        expect(c1?.styleAlternatives).toStrictEqual({
            choices: [
                {
                    requires: 'c14',
                    requiresNamespaces: [
                        'http://schemas.microsoft.com/office/drawing/2007/8/2/chart',
                    ],
                    style: undefined,
                    c14Style: 102,
                },
            ],
            fallback: { style: 2 },
        });
        if (c1?.chart.title?.tx?.type === 'rich') {
            expect(drawingTextBodyToPlainText(c1.chart.title.tx.rich)).toBe('Quarterly Sales');
        } else {
            expect.unreachable('Expected rich title on chart1');
        }
        expect(c1.chart.legend?.legendPos).toBe('b');
        const plot1 = c1.chart.plotArea.charts[0];
        expect(plot1?.type).toBe('barChart');
        if (plot1?.type === 'barChart') {
            expect(plot1.barDir).toBe('col');
            expect(plot1.grouping).toBe('clustered');
            expect(plot1.gapWidth).toBe(150);
            expect(plot1.ser).toHaveLength(2);
            expect(plot1.ser[0]?.tx).toMatchObject({
                type: 'strRef',
                strRef: { f: 'Sheet1!$B$1', strCache: { pts: [{ idx: 0, v: 'Revenue' }] } },
            });
            expect(plot1.ser[0]?.dLbls?.showVal).toBe(true);
            expect(plot1.ser[1]?.tx).toMatchObject({
                type: 'strRef',
                strRef: { f: 'Sheet1!$C$1', strCache: { pts: [{ idx: 0, v: 'Cost' }] } },
            });
            expect(plot1.ser[1]?.val).toMatchObject({
                type: 'numRef',
                numRef: {
                    f: 'Sheet1!$C$2:$C$5',
                    numCache: {
                        ptCount: 4,
                        pts: [
                            { idx: 0, v: '80' },
                            { idx: 1, v: '95' },
                            { idx: 2, v: '90' },
                            { idx: 3, v: '110' },
                        ],
                    },
                },
            });
        }
        expect(c1.chart.plotArea.axes.map((a) => a.type)).toEqual(['catAx', 'valAx']);

        // Chart 2: Line with markers
        const c2 = charts[1];
        expect(c2?.path).toBe('/xl/charts/chart2.xml');
        if (c2?.chart.title?.tx?.type === 'rich') {
            expect(drawingTextBodyToPlainText(c2.chart.title.tx.rich)).toBe('Trend');
        } else {
            expect.unreachable('Expected rich title on chart2');
        }
        const plot2 = c2.chart.plotArea.charts[0];
        expect(plot2?.type).toBe('lineChart');
        if (plot2?.type === 'lineChart') {
            expect(plot2.grouping).toBe('standard');
            expect(plot2.marker).toBe(true);
            expect(plot2.ser).toHaveLength(2);
        }

        // Chart 3: Pie chart
        const c3 = charts[2];
        expect(c3?.path).toBe('/xl/charts/chart3.xml');
        if (c3?.chart.title?.tx?.type === 'rich') {
            expect(drawingTextBodyToPlainText(c3.chart.title.tx.rich)).toBe('Revenue Share');
        } else {
            expect.unreachable('Expected rich title on chart3');
        }
        const plot3 = c3.chart.plotArea.charts[0];
        expect(plot3?.type).toBe('pieChart');
        if (plot3?.type === 'pieChart') {
            expect(plot3.varyColors).toBe(true);
            expect(plot3.firstSliceAng).toBe(0);
            expect(plot3.ser).toHaveLength(1);
            expect(plot3.ser[0]?.dLbls?.showVal).toBe(true);
        }
        expect(c3.chart.plotArea.axes).toEqual([]);

        // Chart 4: XY Scatter
        const c4 = charts[3];
        expect(c4?.path).toBe('/xl/charts/chart4.xml');
        if (c4?.chart.title?.tx?.type === 'rich') {
            expect(drawingTextBodyToPlainText(c4.chart.title.tx.rich)).toBe('Correlation');
        } else {
            expect.unreachable('Expected rich title on chart4');
        }
        const plot4 = c4.chart.plotArea.charts[0];
        expect(plot4?.type).toBe('scatterChart');
        if (plot4?.type === 'scatterChart') {
            expect(plot4.scatterStyle).toBe('lineMarker');
            expect(plot4.ser).toHaveLength(1);
            expect(plot4.ser[0]?.xVal).toMatchObject({
                type: 'numRef',
                numRef: { f: 'Sheet1!$D$2:$D$5', numCache: { ptCount: 4 } },
            });
            expect(plot4.ser[0]?.yVal).toMatchObject({
                type: 'numRef',
                numRef: { f: 'Sheet1!$E$2:$E$5', numCache: { ptCount: 4 } },
            });
        }
        expect(c4.chart.plotArea.axes.map((a) => a.type)).toEqual(['valAx', 'valAx']);
        expect(c4.xmlDocument().root.name).toBe('chartSpace');
    });
});

it('Excel 瀑布图保留兼容性选择、ChartEx 关系和回退形状', () => {
    const parts = openWorkbook(
        loadFixture('excel-native/drawing/chartex-waterfall.xlsx'),
    ).worksheetAt(0)?.parts;
    const drawing = parts?.drawing();
    const obj = directAnchor(drawing?.anchors[0]).object;
    if (!drawing || obj?.type !== 'alternateContent') throw new Error('缺少绘图兼容性分支');
    expect(obj.choices).toMatchObject([
        {
            requires: 'cx1',
            requiresNamespaces: ['http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'],
            objects: [
                {
                    type: 'graphicFrame',
                    graphic: {
                        uri: 'http://schemas.microsoft.com/office/drawing/2014/chartex',
                        chartExRId: 'rId1',
                        chartRId: undefined,
                    },
                },
            ],
        },
    ]);
    expect(drawing.rawPart.resolveRel('rId1')?.path).toBe('/xl/charts/chartEx1.xml');
    const shape = obj.fallback?.objects[0];
    if (shape?.type !== 'sp' || !shape.txBody) throw new Error('缺少回退形状');
    expect(drawingTextBodyToPlainText(shape.txBody)).toContain('此图表在您的 Excel 版本中不可用');
    expect(parts?.charts()).toEqual([]);
});

it.each([
    [
        'slicers-pivot',
        'a14',
        'http://schemas.microsoft.com/office/drawing/2010/main',
        ['Region', 'Product'],
    ],
    [
        'slicers-table',
        'sle15',
        'http://schemas.microsoft.com/office/drawing/2012/slicer',
        ['Product'],
    ],
] as const)('切片器绘图 %s 保留选择与回退，不产生图表引用', (file, requires, namespace, names) => {
    const parts = openWorkbook(loadFixture(`excel-native/workbook/${file}.xlsx`)).worksheetAt(
        0,
    )?.parts;
    const anchors = parts?.drawing()?.anchors ?? [];
    expect(anchors).toHaveLength(names.length);
    for (const [i, entry] of anchors.entries()) {
        const { object } = directAnchor(entry);
        expect(object).toMatchObject({
            type: 'alternateContent',
            choices: [
                {
                    requires,
                    requiresNamespaces: [namespace],
                    objects: [
                        {
                            type: 'graphicFrame',
                            graphic: {
                                uri: 'http://schemas.microsoft.com/office/drawing/2010/slicer',
                                chartRId: undefined,
                                chartExRId: undefined,
                                slicers: [{ name: names[i], extLst: [] }],
                            },
                        },
                    ],
                },
            ],
            fallback: { objects: [{ type: 'sp' }] },
        });
    }
    expect(parts?.charts()).toEqual([]);
});

it('复选框的隐藏阴影与直接效果分开读取', () => {
    const drawing = openWorkbook(loadFixture('excel-native/drawing/checkbox-anchors.xlsx'))
        .worksheetAt(0)
        ?.parts.drawing();
    const shadow = {
        dist: 35921,
        dir: 2700000,
        algn: 'ctr',
        rotWithShape: false,
        color: { type: 'srgbClr', val: '808080' },
    };
    const spPr = {
        effectLst: { outerShdw: undefined },
        extLst: [
            { type: 'hiddenFill', fill: { color: { val: '000000' } } },
            { type: 'hiddenLine', ln: { w: 1, fill: { color: { val: 'FFFFFF' } } } },
            {
                type: 'hiddenEffects',
                uri: '{AF507438-7753-43E0-B8FC-AC1667EBCBE1}',
                effectLst: { outerShdw: shadow },
            },
        ],
    };
    expect(drawing?.anchors).toMatchObject(
        [1025, 1026, 1027].map((id) => ({
            choices: [{ anchors: [{ object: { type: 'sp', cNvPr: { id }, spPr } }] }],
        })),
    );
});

it('Strict 绘图中的隐藏阴影保留颜色，未绑定前缀仍拒绝', () => {
    const files = unzipSync(loadFixture('excel-native/drawing/checkbox-anchors.xlsx'));
    const path = 'xl/drawings/drawing1.xml';
    const xml = files[path];
    if (!xml) throw new Error(path);
    const main = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const strict = strFromU8(xml)
        .replaceAll('baseline="0"', 'baseline="0%"')
        .replace(main, 'http://purl.oclc.org/ooxml/drawingml/main')
        .replace(
            'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
            'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing',
        )
        .replaceAll('<a14:hiddenFill>', `<a14:hiddenFill xmlns:a="${main}">`)
        .replaceAll('<a14:hiddenLine ', `<a14:hiddenLine xmlns:a="${main}" `);
    files[path] = strToU8(strict);
    const wb = openWorkbook(zipSync(files));
    const drawing = wb.worksheetAt(0)?.parts.drawing();
    expect(drawing?.anchors[0]).toMatchObject({
        choices: [
            {
                anchors: [
                    {
                        object: {
                            spPr: {
                                extLst: [
                                    { type: 'hiddenFill' },
                                    { type: 'hiddenLine' },
                                    {
                                        type: 'hiddenEffects',
                                        effectLst: {
                                            outerShdw: {
                                                dist: 35921,
                                                dir: 2700000,
                                                color: { type: 'srgbClr', val: '808080' },
                                            },
                                        },
                                    },
                                ],
                            },
                        },
                    },
                ],
            },
        ],
    });
    expect(wb.diagnostics()).toEqual([]);
    files[path] = strToU8(strict.replaceAll('a:outerShdw', 'unbound:outerShdw'));
    expect(() => openWorkbook(zipSync(files)).worksheetAt(0)?.parts.drawing()).toThrowError(
        /unbound/i,
    );
});

it('Excel 的三个复选框各有一个包裹完整锚点的选择分支和一个空回退', () => {
    const wb = openWorkbook(loadFixture('excel-native/drawing/checkbox-anchors.xlsx'));
    const drawing = wb.worksheetAt(0)?.parts.drawing();
    expect(drawing?.anchors).toMatchObject(
        ['Flag', 'Second', 'Third'].map((name) => ({
            type: 'alternateContent',
            choices: [
                {
                    requires: 'a14',
                    requiresNamespaces: ['http://schemas.microsoft.com/office/drawing/2010/main'],
                    anchors: [{ type: 'twoCellAnchor', object: { type: 'sp', cNvPr: { name } } }],
                },
            ],
            fallback: { anchors: [] },
        })),
    );
    expect(drawing?.anchors[0]).toMatchObject({
        choices: [{ anchors: [{ from: { col: 1, row: 2, colOff: 88900, rowOff: 0 } }] }],
    });
});

describe('普通图表的绘图分支', () => {
    it('按锚点、选择和回退顺序读取不同图表', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/charts.xlsx'));
        const file = 'xl/drawings/drawing1.xml';
        const original = files[file];
        if (!original) throw new Error('缺少绘图');
        const xml = strFromU8(original);
        const anchors = xml.match(/<xdr:twoCellAnchor>.*?<\/xdr:twoCellAnchor>/gs);
        if (anchors?.length !== 4) throw new Error('需要四个锚点');
        const branches = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
            <mc:Choice Requires="xdr">${anchors[2]}${anchors[0]}</mc:Choice>
            <mc:Choice Requires="a">
                <mc:AlternateContent>
                    <mc:Choice Requires="xdr">${anchors[3]}</mc:Choice>
                    <mc:Fallback>${anchors[0]}</mc:Fallback>
                </mc:AlternateContent>
            </mc:Choice>
            <mc:Fallback>${anchors[1]}</mc:Fallback></mc:AlternateContent>`;
        files[file] = strToU8(
            xml.replace(anchors.join(''), `${anchors[1]}${branches}${anchors[0]}`),
        );
        const sheet = openWorkbook(zipSync(files)).worksheetAt(0);
        expect(sheet?.parts.charts().map((chart) => chart.path)).toEqual(
            [2, 3, 1, 4, 1, 2, 1].map((id) => `/xl/charts/chart${id}.xml`),
        );
    });

    function partsWithBranches(fallbackId: string, position: 'anchor' | 'object') {
        const files = unzipSync(loadFixture('excel-native/drawing/shapes-chart-picture.xlsx'));
        const file = 'xl/drawings/drawing1.xml';
        const original = files[file];
        if (!original) throw new Error('缺少绘图');
        files[file] = strToU8(
            strFromU8(original).replace(
                position === 'anchor'
                    ? /<xdr:twoCellAnchor\b[^>]*>(?:(?!<\/xdr:twoCellAnchor>).)*?<xdr:graphicFrame\b.*?<\/xdr:twoCellAnchor>/s
                    : /<xdr:graphicFrame\b.*?<\/xdr:graphicFrame>/s,
                (fragment) =>
                    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
                <mc:Choice Requires="xdr">${fragment}</mc:Choice>
                <mc:Fallback>${fragment.replace('r:id="rId1"', `r:id="${fallbackId}"`)}</mc:Fallback>
            </mc:AlternateContent>`,
            ),
        );
        const sheet = openWorkbook(zipSync(files)).worksheetAt(0);
        if (!sheet) throw new Error('缺少工作表');
        return sheet.parts;
    }

    it.each(['object', 'anchor'] as const)(
        '保留选择与回退分支的重复引用并复用同一图表，%s',
        (position) => {
            const charts = partsWithBranches('rId1', position).charts();
            expect(charts).toHaveLength(2);
            expect(charts[0]).toBe(charts[1]);
        },
    );

    it.each(['object', 'anchor'] as const)(
        '读取普通图表时才报告回退分支的悬空关系，%s',
        (position) => {
            const parts = partsWithBranches('missing', position);
            expect(parts.drawing()).toBeDefined();
            expect(() => parts.charts()).toThrow(
                expect.objectContaining({ code: 'INVALID_CHART' }),
            );
        },
    );
});

describe('形状几何', () => {
    it('从 Excel 重存的自定义形状读取两类手柄、连接点、文本矩形与三条有序路径', () => {
        const wb = openWorkbook(loadFixture('excel-resaved/drawing/custom-geometry.xlsx'));
        const object = directAnchor(wb.worksheetAt(0)?.parts.drawing()?.anchors[0]).object;
        if (object?.type !== 'sp') throw new Error('缺少自定义形状');
        expect(object.spPr.prstGeom).toBeUndefined();
        const geometry = object.spPr.custGeom;
        expect(geometry?.avLst).toEqual([
            { name: 'adjX', fmla: 'val 40000' },
            { name: 'adjAng', fmla: 'val 5400000' },
            { name: 'adjR', fmla: 'val 25000' },
        ]);
        expect(geometry?.gdLst).toHaveLength(7);
        expect(geometry?.gdLst?.[1]).toEqual({ name: 'ax', fmla: '*/ w p 100000' });
        expect(geometry?.ahLst).toMatchObject([
            {
                type: 'ahXY',
                gdRefX: 'adjX',
                minX: undefined,
                maxX: 100000,
                pos: { x: 'ax', y: 't' },
            },
            {
                type: 'ahPolar',
                gdRefR: 'adjR',
                minR: undefined,
                maxR: 50000,
                gdRefAng: 'adjAng',
                minAng: 0,
                maxAng: 21599999,
                pos: { x: 'px', y: 'py' },
            },
        ]);
        expect(geometry?.cxnLst).toEqual([
            { ang: '3cd4', pos: { x: 'ax', y: 't' } },
            { ang: 0, pos: { x: 'r', y: 'vc' } },
        ]);
        expect(geometry?.rect).toEqual({ l: 'wd4', t: 'hd4', r: 'ax', b: 'b' });
        expect(geometry?.pathLst).toHaveLength(3);
        expect(geometry?.pathLst[0]).toMatchObject({
            w: 20000,
            h: 12000,
            fill: undefined,
            commands: [
                { type: 'moveTo', pt: { x: 0, y: 6000 } },
                { type: 'lnTo', pt: { x: 2000, y: 2000 } },
                {
                    type: 'quadBezTo',
                    pt: [
                        { x: 4000, y: 0 },
                        { x: 6000, y: 2000 },
                    ],
                },
                {
                    type: 'cubicBezTo',
                    pt: [
                        { x: 8000, y: 4000 },
                        { x: 10000, y: 0 },
                        { x: 14000, y: 2000 },
                    ],
                },
                { type: 'arcTo', wR: 4000, hR: 4000, stAng: 16200000, swAng: 5400000 },
                { type: 'lnTo', pt: { x: 14000, y: 11000 } },
                { type: 'close' },
            ],
        });
        expect(geometry?.pathLst[1]?.commands[1]).toEqual({
            type: 'lnTo',
            pt: { x: 'ax', y: 't' },
        });
        expect(geometry?.pathLst[2]).toMatchObject({
            fill: 'none',
            extrusionOk: false,
            commands: [
                { type: 'moveTo', pt: { x: 'px', y: 'py' } },
                { type: 'arcTo', wR: 'ry', hR: 'ry', stAng: 'adjAng', swAng: -5400000 },
            ],
        });
    });

    it('读取 Excel 圆角矩形的调整值', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/rounded-rectangle.xlsx'));
        const object = directAnchor(wb.worksheetAt(0)?.parts.drawing()?.anchors[0]).object;
        if (object?.type !== 'sp') throw new Error('缺少预设形状');
        expect(object.spPr.custGeom).toBeUndefined();
        expect(object.spPr.prstGeom).toEqual({
            prst: 'roundRect',
            avLst: [{ name: 'adj', fmla: 'val 40000' }],
        });
    });

    it('绘图中的路径无效时，按需读取才抛出带 DrawingMlError 原因的 XlsxError', () => {
        const files = unzipSync(loadFixture('excel-resaved/drawing/custom-geometry.xlsx'));
        const part = 'xl/drawings/drawing1.xml';
        const xml = strFromU8(files[part] ?? new Uint8Array());
        files[part] = strToU8(xml.replace('<a:close/>', '<a:lnTo/>'));
        const sheet = openWorkbook(zipSync(files)).worksheetAt(0);
        expect(() => sheet?.parts.drawing()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({ code: 'INVALID_DRAWING', name: 'DrawingMlError' }),
            }),
        );
    });

    it('图表背景沿用同一几何读取器，缺少路径列表时直接报告图表错误', () => {
        const chart = (geometry: string) => {
            const files = unzipSync(loadFixture('excel-native/drawing/shapes-chart-picture.xlsx'));
            const part = 'xl/charts/chart1.xml';
            const xml = strFromU8(files[part] ?? new Uint8Array());
            files[part] = strToU8(
                xml.replace('</c:chart>', `</c:chart><c:spPr>${geometry}</c:spPr>`),
            );
            return openWorkbook(zipSync(files)).worksheetAt(0)?.parts.charts()[0];
        };
        const result = chart(
            '<a:custGeom><a:pathLst><a:path><a:close/></a:path></a:pathLst></a:custGeom>',
        );
        expect(result?.spPr?.custGeom?.pathLst[0]?.commands).toEqual([{ type: 'close' }]);
        expect(() => chart('<a:custGeom/>')).toThrowError(
            expect.objectContaining({
                name: 'DrawingMlError',
                code: 'INVALID_CHART',
                path: '/xl/charts/chart1.xml',
            }),
        );
    });
});

describe('Excel 图片平铺', () => {
    it('在形状、图片和图表背景中保留各自的平铺参数，按所属 Part 解析图片关系', () => {
        const sheet = openWorkbook(
            loadFixture('excel-resaved/drawing/picture-tiling.xlsx'),
        ).worksheetAt(0);
        const drawing = sheet?.parts.drawing();
        const chart = sheet?.parts.charts()[0];
        const shape = directAnchor(drawing?.anchors[0]).object;
        const picture = directAnchor(drawing?.anchors[2]).object;
        if (
            shape?.type !== 'sp' ||
            shape.spPr.fill?.type !== 'blipFill' ||
            picture?.type !== 'pic' ||
            chart?.spPr?.fill?.type !== 'blipFill'
        ) {
            throw new Error('missing tiled fills');
        }
        const shapeFill = shape.spPr.fill.blipFill;
        const pictureFill = picture.blipFill;
        const chartFill = chart.spPr.fill.blipFill;
        expect(shapeFill.tile).toStrictEqual({
            tx: 44450,
            ty: -25400,
            sx: 62500,
            sy: 125000,
            flip: 'xy',
            algn: 'br',
        });
        expect(pictureFill.tile).toStrictEqual({
            tx: 12700,
            ty: -25400,
            sx: 80000,
            sy: 150000,
            flip: 'x',
            algn: 'tr',
        });
        expect(chartFill.tile).toStrictEqual({
            tx: -12700,
            ty: 0,
            sx: 50000,
            sy: 200000,
            flip: 'y',
            algn: 'ctr',
        });
        for (const [owner, fill] of [
            [drawing, shapeFill],
            [drawing, pictureFill],
            [chart, chartFill],
        ] as const) {
            expect(fill.stretch).toBeUndefined();
            const id = fill.blip?.embed;
            if (!id) throw new Error('missing embedded image');
            expect(owner?.rawPart.resolveRel(id)?.path).toBe('/xl/media/image1.png');
        }
    });
});

describe('Excel 透视缓存记录', () => {
    function sample(mode: string) {
        const wb = openWorkbook(loadFixture(`excel-resaved/workbook/pivot-records-${mode}.xlsx`));
        const [ref] = wb.parts.workbook.pivotCaches;
        if (!ref) throw new Error('缺少透视缓存引用');
        return { wb, cacheId: ref.cacheId };
    }

    it('保留共享字段索引、布尔、错误、空值和负数', () => {
        const { wb, cacheId } = sample('inline');
        const part = wb.parts.pivotCacheRecords(cacheId);
        expect(part?.count).toBe(4);
        expect(part?.records.map((row) => row.items)).toMatchObject([
            [
                { type: 'x', v: 0 },
                { type: 'b', v: true },
                { type: 'n', v: -1.5 },
            ],
            [
                { type: 'x', v: 1 },
                { type: 'b', v: false },
                { type: 'n', v: 12 },
            ],
            [
                { type: 'x', v: 0 },
                { type: 'e', v: '#N/A' },
                { type: 'n', v: 3 },
            ],
            [{ type: 'x', v: 2 }, { type: 'm' }, { type: 'n', v: 4 }],
        ]);
        expect(wb.worksheet('Sales')?.cell('B13').value).toBe(17.5);
    });

    it.each([
        ['dates', ['2023-03-17', '2023-03-18', '2023-03-19', '2023-03-20']],
        ['serial', ['1900-02-27', '1900-02-28', '1900-03-01', '1900-03-02']],
    ] as const)('按记录文件的日期时间原文读取 %s', (mode, dates) => {
        const { wb, cacheId } = sample(mode);
        const items = wb.parts.pivotCacheRecords(cacheId)?.records.map((row) => row.items[1]);
        expect(items).toMatchObject(dates.map((date) => ({ type: 'd', v: `${date}T06:00:00` })));
        if (mode === 'serial') {
            expect(wb.date1904).toBe(false);
            expect(wb.worksheet('Sales')?.cell('B3').value).toBe(60.25);
        }
    });

    it('用非连续的缓存 ID 区分两份记录', () => {
        const { parts } = openWorkbook(
            loadFixture('excel-native/workbook/pivot-cache-references.xlsx'),
        );
        const names = parts.pivotCacheRecords(0)?.records.map((row) => {
            const item = row.items[1];
            return item?.type === 's' ? item.v : undefined;
        });
        expect(names).toEqual(['Tea', 'Coffee', 'Tea', 'Coffee']);
        expect(parts.pivotCacheRecords(4)?.records.map((row) => row.items[1])).toMatchObject([
            { type: 'n', v: 5 },
            { type: 'n', v: 4 },
            { type: 'n', v: 2 },
        ]);
        expect(parts.pivotCacheRecords(1)).toBeUndefined();
    });

    it('关闭保存数据时即使 recordCount 为正也没有记录 Part', () => {
        const { parts } = openWorkbook(
            loadFixture('excel-native/workbook/pivot-cache-no-records.xlsx'),
        );
        const [ref] = parts.workbook.pivotCaches;
        if (!ref) throw new Error('missing pivot cache');
        expect(parts.pivotCacheDefinitions()[0]?.recordCount).toBe(4);
        expect(parts.pivotCacheRecords(ref.cacheId)).toBeUndefined();
    });
});

describe('Excel 透视缓存定义', () => {
    it('Excel 计算项的公式与作用区域分别保留，不从引用补写 field', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/pivot-calculated-items.xlsx'));
        const [cache] = wb.parts.pivotCacheDefinitions();
        expect(cache?.cacheFields.fields[0]?.sharedItems?.items.slice(3)).toMatchObject([
            { type: 's', v: 'Coast', f: true },
            { type: 's', v: 'Gap', f: true },
        ]);
        const target = (v: number) => ({
            cacheIndex: true,
            outline: false,
            fieldPosition: 0,
            references: { count: 1, items: [{ field: 0, count: 1, x: [{ v }] }] },
        });
        expect(cache?.calculatedItems).toMatchObject({
            count: 2,
            items: [
                { field: undefined, formula: 'Region[East]+Region[West]', pivotArea: target(3) },
                { field: undefined, formula: 'Region[West]-Region[East]', pivotArea: target(4) },
            ],
        });
        expect(wb.worksheet('Sales')?.cell('B13').value).toBe(22);
    });
    it('保留手工分页中重复的 Q1 标签和各自的索引', () => {
        const wb = openWorkbook(
            loadFixture('excel-native/workbook/pivot-consolidation-labels.xlsx'),
        );
        const [def] = wb.parts.pivotCacheDefinitions();
        expect(def?.cacheSource).toMatchObject({
            type: 'consolidation',
            consolidation: {
                autoPage: false,
                pages: {
                    count: 2,
                    fields: [
                        { count: 2, items: [{ name: 'Jan' }, { name: 'Feb' }] },
                        { count: 2, items: [{ name: 'Q1' }, { name: 'Q1' }] },
                    ],
                },
                rangeSets: {
                    count: 2,
                    ranges: [
                        { i1: 0, i2: 0, ref: 'G1:I3', sheet: 'Sheet1' },
                        { i1: 1, i2: 1, ref: 'G6:I8', sheet: 'Sheet1' },
                    ],
                },
            },
        });
        expect(def?.cacheFields.fields[4]?.sharedItems?.items).toMatchObject([
            { type: 's', v: 'Q1' },
        ]);
    });
    it('自动分页时保留省略的 autoPage 和 Excel 写出的项目名称', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/pivot-consolidation-auto.xlsx'));
        const [def] = wb.parts.pivotCacheDefinitions();
        expect(def?.cacheSource.consolidation).toMatchObject({
            autoPage: undefined,
            pages: { count: 1, fields: [{ items: [{ name: '项1' }, { name: '项2' }] }] },
            rangeSets: {
                ranges: [
                    { i1: 0, i2: undefined },
                    { i1: 1, i2: undefined },
                ],
            },
        });
    });
    it('按需读取透视缓存中的服务器格式，未绑定前缀仍拒绝', () => {
        const files = unzipSync(loadFixture('excel-native/workbook/pivot-cache-references.xlsx'));
        const key = 'xl/pivotCache/pivotCacheDefinition1.xml';
        const xml = files[key];
        assert.isDefined(xml);
        const open = (name: string) => {
            files[key] = strToU8(
                strFromU8(xml).replace(
                    '</cacheFields>',
                    `</cacheFields><tupleCache><serverFormats><serverFormat culture="zh-CN" ${name}="0"/></serverFormats></tupleCache>`,
                ),
            );
            return openWorkbook(zipSync(files));
        };
        const part = open('format').parts.pivotCacheDefinition(0);
        expect(part?.tupleCacheData?.serverFormats?.items).toEqual([
            { culture: 'zh-CN', format: '0' },
        ]);
        expect(part?.diagnostics).toEqual([]);
        const invalid = open('unbound:format');
        expect(() => invalid.parts.pivotCacheDefinition(0)).toThrowError(
            expect.objectContaining({ code: 'MALFORMED_XML' }),
        );
    });
    it('按工作簿顺序延迟加载并复用定义，区分空共享项和数值统计', () => {
        const { parts } = openWorkbook(
            loadFixture('excel-native/workbook/pivot-cache-references.xlsx'),
        );
        const definitions = parts.pivotCacheDefinitions();
        expect(parts.pivotCacheDefinitions()).toBe(definitions);
        expect(definitions).toHaveLength(2);
        const [first, second] = definitions;
        expect(parts.pivotCacheDefinition(0)).toBe(first);
        expect(parts.pivotCacheDefinition(4)).toBe(second);
        expect(first).toMatchObject({
            rId: 'rId1',
            saveData: undefined,
            refreshedBy: 'fixture',
            recordCount: 4,
            createdVersion: 8,
            minRefreshableVersion: 3,
            cacheSource: { type: 'worksheet', worksheetSource: { sheet: 'Sales', ref: 'A1:C5' } },
            cacheFields: {
                count: 3,
                fields: [
                    {
                        name: 'Region',
                        sharedItems: {
                            count: 3,
                            items: [
                                { type: 's', v: 'East' },
                                { type: 's', v: 'West' },
                                { type: 's', v: 'North' },
                            ],
                        },
                    },
                    { name: 'Product', sharedItems: { count: undefined, items: [] } },
                    {
                        name: 'Amount',
                        sharedItems: {
                            containsInteger: true,
                            containsString: false,
                            minValue: 3,
                            maxValue: 12,
                            items: [],
                        },
                    },
                ],
            },
        });
        expect(second).toMatchObject({
            recordCount: 3,
            cacheSource: { worksheetSource: { ref: 'E1:F4' } },
        });
        expect(first?.xmlDocument()).toBe(first?.xmlDocument());
        expect(first?.xmlDocument().root.name).toBe('pivotCacheDefinition');
        expect(first?.extLst.map((ext) => ext.type)).toEqual([
            'pivotCacheDefinition',
            'dataSourceClean',
        ]);
    });

    it.each([
        ['edited', undefined, 7, 26],
        ['reopened', true, 7, 26],
        ['refreshed', true, 77, 96],
    ] as const)('按源区域区分两份缓存的同步声明与实际记录 %s', (file, flag, amount, total) => {
        const wb = openWorkbook(loadFixture(`excel-native/workbook/pivot-cache-${file}.xlsx`));
        const sales = wb.worksheet('Sales');
        expect(sales?.cell('C2').value).toBe(77);
        expect(sales?.cell('B13').value).toBe(total);
        const caches = wb.parts.workbook.pivotCaches.map(({ cacheId }) => {
            const def = wb.parts.pivotCacheDefinition(cacheId);
            const marker = def?.extLst.find((entry) => entry.type === 'dataSourceClean');
            return {
                ref: def?.cacheSource.worksheetSource?.ref,
                marker,
                item: wb.parts.pivotCacheRecords(cacheId)?.records[0]?.items.at(-1),
            };
        });
        expect(caches).toHaveLength(2);
        expect(caches).toContainEqual(
            expect.objectContaining({
                ref: 'A1:C5',
                marker: flag === undefined ? undefined : expect.objectContaining({ value: flag }),
                item: expect.objectContaining({ type: 'n', v: amount }),
            }),
        );
        expect(caches).toContainEqual(
            expect.objectContaining({
                ref: 'E1:F4',
                marker: expect.objectContaining({ value: true }),
                item: expect.objectContaining({ type: 'n', v: 5 }),
            }),
        );
    });

    it('保留混合字段中布尔、数字、错误和空值的顺序', () => {
        const [def] = openWorkbook(
            loadFixture('excel-resaved/workbook/pivot-cache-mixed.xlsx'),
        ).parts.pivotCacheDefinitions();
        expect(def?.refreshOnLoad).toBe(true);
        expect(def?.missingItemsLimit).toBe(0);
        expect(def?.cacheFields.fields[0]?.sharedItems).toMatchObject({
            containsBlank: true,
            containsMixedTypes: true,
            containsNumber: true,
            minValue: -1.5,
            maxValue: -1.5,
            count: 4,
            items: [
                { type: 'b', v: true },
                { type: 'n', v: -1.5 },
                { type: 'e', v: '#N/A' },
                { type: 'm' },
            ],
        });
    });
    it('保留 Excel 声明的日期边界和最后一项的差异', () => {
        const [def] = openWorkbook(
            loadFixture('excel-resaved/workbook/pivot-cache-dates.xlsx'),
        ).parts.pivotCacheDefinitions();
        const field = def?.cacheFields.fields[0];
        expect(field?.numFmtId).toBe(14);
        expect(field?.sharedItems).toMatchObject({
            containsDate: true,
            containsNonDate: false,
            minDate: '2023-03-17T00:00:00',
            maxDate: '2023-03-21T00:00:00',
        });
        expect(field?.sharedItems?.items[3]).toMatchObject({ type: 'd', v: '2023-03-20T00:00:00' });
    });
    it('未保存源记录时保留非零记录数和缺失的关系 ID', () => {
        const [def] = openWorkbook(
            loadFixture('excel-native/workbook/pivot-cache-no-records.xlsx'),
        ).parts.pivotCacheDefinitions();
        expect(def).toMatchObject({ saveData: false, recordCount: 4, rId: undefined });
        expect(def?.rawPart.relationships()).toHaveLength(0);
    });
});

it.each(['pivot', 'table'])('Excel 切片器引用与透视缓存扩展 %s', (kind) => {
    const wb = openWorkbook(loadFixture(`excel-native/workbook/slicers-${kind}.xlsx`));
    const ws = wb.worksheetAt(0)?.parts;
    const table = kind === 'table';
    expect(wb.parts.workbook.extLst.find((x) => x.type === 'slicerCaches')).toMatchObject({
        namespace: table
            ? 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'
            : 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
        slicerCaches: table ? [{ rId: 'rId2' }] : [{ rId: 'rId3' }, { rId: 'rId4' }],
    });
    expect(ws?.worksheet.extLst).toContainEqual(
        expect.objectContaining({ type: 'slicerList', slicers: [{ rId: 'rId3' }] }),
    );
    if (!table) {
        expect(wb.parts.workbook.pivotCaches[0]?.cacheId).toBe(2);
        expect(wb.parts.pivotCacheDefinitions()[0]?.extLst[0]).toMatchObject({
            type: 'pivotCacheDefinition',
            pivotCacheId: 1020427277,
            slicerData: undefined,
        });
    }
});

it('读取原生和调整后的切片器视图，保留默认属性省略', () => {
    const views = (name: string) => openWorkbook(loadFixture(name)).worksheetAt(0)?.parts.slicers();
    expect(views('excel-native/workbook/pivot-cache-references.xlsx')).toEqual([]);
    const native = views('excel-native/workbook/slicers-pivot.xlsx');
    expect(native).toHaveLength(1);
    expect(native?.[0]?.slicers).toMatchObject([
        {
            name: 'Region',
            cache: '切片器_Region',
            rowHeight: 230716,
            columnCount: undefined,
            showCaption: undefined,
        },
        { name: 'Product', cache: '切片器_Product', caption: 'Product' },
    ]);
    expect(native?.[0]?.xmlDocument()).toBe(native?.[0]?.xmlDocument());
    expect(native?.[0]?.xmlDocument().root.name).toBe('slicers');
    expect(views('excel-resaved/workbook/slicers-display.xlsx')?.[0]?.slicers[1]).toMatchObject({
        name: 'Product',
        uid: '{BC48BC5C-E315-6E48-8CB3-664B4B915ACC}',
        caption: 'Filter by item',
        columnCount: 2,
        style: 'SlicerStyleDark1',
        showCaption: false,
        lockedPosition: true,
        startItem: undefined,
    });
    expect(views('excel-native/workbook/slicers-table.xlsx')?.[0]?.slicers).toMatchObject([
        { name: 'Product' },
    ]);
});

describe('Excel 线条虚线', () => {
    it('按声明区分 12 条连接线，方点和圆点共享 dot', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/line-dashes.xlsx'));
        const lines = wb
            .worksheetAt(0)
            ?.parts.drawing()
            ?.anchors.flatMap((entry) => {
                const { object } = directAnchor(entry);
                return object.type === 'cxnSp' ? [object.spPr.ln] : [];
            });
        expect(lines?.map((line) => line?.dash)).toEqual(
            [
                'solid',
                'dot',
                'dot',
                'dash',
                'dashDot',
                'sysDashDotDot',
                'lgDash',
                'lgDashDot',
                'lgDashDotDot',
                'sysDash',
                'sysDot',
                'sysDashDot',
            ].map((val) => ({ type: 'prstDash', val })),
        );
        expect(lines?.[1]?.cap).toBe('sq');
        expect(lines?.[2]?.cap).toBe('rnd');
    });
});

describe('Excel 绘图效果列表', () => {
    function effects(bytes: Uint8Array) {
        const wb = openWorkbook(bytes);
        return wb.worksheets().map((sheet) => {
            const obj = directAnchor(sheet.parts.drawing()?.anchors[0]).object;
            if (obj.type !== 'sp') throw new Error('missing shape');
            return obj.spPr.effectLst;
        });
    }

    it('保留颜色变换、显式旋转开关与省略的属性', () => {
        const lists = effects(loadFixture('excel-native/drawing/outer-shadow.xlsx'));
        expect(lists[0]?.outerShdw).toMatchObject({
            blurRad: 57150,
            dist: 63500,
            dir: 3187822,
            rotWithShape: false,
            color: { type: 'srgbClr', val: '0C2238', transforms: [{ type: 'alpha', val: 75000 }] },
        });
        expect(lists[1]?.outerShdw).toMatchObject({
            dist: 76200,
            dir: 10800000,
            sx: 1200,
            sy: 1200,
            color: { type: 'scrgbClr', r: 0, g: 0, b: 0 },
        });
        expect(lists[1]?.outerShdw?.blurRad).toBeUndefined();
        expect(lists[1]?.outerShdw?.rotWithShape).toBeUndefined();
        expect(lists[2]).toBeUndefined();
    });
    function chartWithEffects(effect: string) {
        const files = unzipSync(loadFixture('excel-native/drawing/shapes-chart-picture.xlsx'));
        const part = 'xl/charts/chart1.xml';
        const xml = strFromU8(files[part] ?? new Uint8Array());
        const props = `<c:spPr><a:effectLst>${effect}</a:effectLst></c:spPr>`;
        files[part] = strToU8(xml.replace('</c:chart>', `</c:chart>${props}`));
        return openWorkbook(zipSync(files)).worksheetAt(0);
    }
    it('图表背景沿用绘图效果的省略规则和颜色模型', () => {
        const ws = chartWithEffects(
            '<a:glow><a:schemeClr val="accent3"/></a:glow><a:softEdge rad="0"/>',
        );
        expect(ws?.parts.charts()[0]?.spPr?.effectLst).toMatchObject({
            glow: { rad: undefined, color: { type: 'schemeClr', val: 'accent3' } },
            softEdge: { rad: 0 },
        });
    });
    it.each(['<a:outerShdw/>', '<a:glow/>', '<a:softEdge rad="-1"/>'])(
        '图表背景效果 %s 非法时按需报告图表路径',
        (effect) => {
            const ws = chartWithEffects(effect);
            expect(() => ws?.parts.charts()).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART', path: '/xl/charts/chart1.xml' }),
            );
        },
    );

    it('区分两种效果并存、仅发光和仅柔化边缘', () => {
        const lists = effects(loadFixture('excel-native/drawing/glow-soft-edge.xlsx'));
        expect(lists).toMatchObject([
            {
                glow: { rad: 57150, color: { type: 'srgbClr', val: '0C2238', transforms: [] } },
                softEdge: { rad: 31750 },
            },
            {
                glow: { rad: 114300, color: { type: 'schemeClr', val: 'accent2', transforms: [] } },
                softEdge: undefined,
            },
            { glow: undefined, softEdge: { rad: 317500 } },
        ]);
    });
    it('绘图柔化边缘缺少半径时按需保留错误链', () => {
        const files = unzipSync(loadFixture('excel-native/drawing/glow-soft-edge.xlsx'));
        const part = 'xl/drawings/drawing1.xml';
        const xml = strFromU8(files[part] ?? new Uint8Array());
        files[part] = strToU8(xml.replace('<a:softEdge rad="31750"/>', '<a:softEdge/>'));
        const ws = openWorkbook(zipSync(files)).worksheetAt(0);
        expect(() => ws?.parts.drawing()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({
                    code: 'INVALID_DRAWING',
                    path: '/xl/drawings/drawing1.xml',
                }),
            }),
        );
    });
});

describe('Excel 渐变填充', () => {
    it('读取三个 Excel 形状的渐变方向、中心与平铺区域', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/gradient-shading.xlsx'));
        const fills = wb.worksheets().map((sheet) => {
            const shape = directAnchor(sheet.parts.drawing()?.anchors[0]).object;
            const fill = shape.type === 'sp' ? shape.spPr?.fill : undefined;
            if (fill?.type !== 'gradFill') throw new Error('missing gradient');
            expect(fill.stops.map(({ pos }) => pos)).toEqual([0, 100000]);
            return fill;
        });
        expect(fills.map((fill) => fill.shade)).toEqual([
            { type: 'lin', ang: 2700000, scaled: true },
            { type: 'path', path: 'rect', fillToRect: { l: 50000, t: 50000, r: 50000, b: 50000 } },
            { type: 'path', path: 'rect', fillToRect: { t: 100000, r: 100000 } },
        ]);
        const empty = { l: undefined, t: undefined, r: undefined, b: undefined };
        expect(fills.map((fill) => fill.tileRect)).toStrictEqual([
            empty,
            empty,
            { l: -100000, t: undefined, r: undefined, b: -100000 },
        ]);
    });

    it('图表背景读取渐变方向，超出角度范围时报告图表路径', () => {
        const chart = (angle: number) => {
            const files = unzipSync(loadFixture('excel-native/drawing/shapes-chart-picture.xlsx'));
            const part = 'xl/charts/chart1.xml';
            const xml = strFromU8(files[part] ?? new Uint8Array());
            const fill = `<a:gradFill><a:lin ang="${angle}"/></a:gradFill>`;
            files[part] = strToU8(xml.replace('</c:chart>', `</c:chart><c:spPr>${fill}</c:spPr>`));
            return openWorkbook(zipSync(files)).worksheetAt(0)?.parts.charts()[0];
        };
        expect(chart(5400000)?.spPr?.fill).toMatchObject({
            type: 'gradFill',
            shade: { type: 'lin', ang: 5400000 },
        });
        expect(() => chart(21600000)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/xl/charts/chart1.xml' }),
        );
    });
});

it('瀑布图的分类、数值和系列标题分别保留工作簿隐藏名称', () => {
    const parts = openWorkbook(
        loadFixture('excel-native/drawing/chartex-waterfall.xlsx'),
    ).worksheetAt(0)?.parts;
    const ex = parts?.chartExs()[0];
    expect(parts?.chartExs()).toBe(parts?.chartExs());
    expect(ex?.chartData.data).toMatchObject([
        {
            id: 0,
            dimensions: [
                {
                    kind: 'strDim',
                    type: 'cat',
                    f: { text: '_xlchart.v1.0', dir: undefined },
                    levels: [],
                },
                { kind: 'numDim', type: 'val', f: { text: '_xlchart.v1.2' }, levels: [] },
            ],
        },
    ]);
    expect(ex?.chart?.plotArea.plotAreaRegion.series).toMatchObject([
        {
            layoutId: 'waterfall',
            dataId: 0,
            tx: { txData: { f: { text: '_xlchart.v1.1' }, v: 'Amount' } },
        },
    ]);
    expect(ex?.chart?.plotArea.axes).toMatchObject([
        { id: 0, catScaling: { gapWidth: 0.5 } },
        { id: 1, valScaling: {} },
    ]);
    expect(ex?.chart?.legend).toMatchObject({ pos: 't', align: 'ctr', overlay: false });
});
it('同一张表内的折线图和直方图从各自的关系读取', () => {
    const parts = openWorkbook(loadFixture('excel-native/drawing/chartex-mixed.xlsx')).worksheetAt(
        0,
    )?.parts;
    expect(parts?.charts().map((p) => p.path)).toEqual(['/xl/charts/chart1.xml']);
    expect(parts?.chartExs()).toMatchObject([
        {
            path: '/xl/charts/chartEx1.xml',
            chartData: {
                data: [{ id: 0, dimensions: [{ type: 'val', f: { text: '_xlchart.v1.1' } }] }],
            },
            chart: {
                plotArea: {
                    plotAreaRegion: {
                        series: [{ layoutId: 'clusteredColumn', tx: { txData: { v: 'Scores' } } }],
                    },
                },
            },
        },
    ]);
    expect(
        openWorkbook(loadFixture('excel-native/workbook/sheets-and-chart-tabs.xlsx'))
            .worksheetAt(0)
            ?.parts.chartExs(),
    ).toEqual([]);
});

it('排列图的柱形与折线系列分别按 val 引用坐标轴，同表其他图表仍可读取', () => {
    const wb = openWorkbook(loadFixture('excel-native/drawing/chartex-series.xlsx'));
    const parts = wb.worksheetAt(0)?.parts.chartExs() ?? [];
    const series = parts.map((part) => part.chart?.plotArea.plotAreaRegion.series);
    expect(series.map((group) => group?.map((item) => item.layoutId))).toEqual([
        ['boxWhisker'],
        ['treemap'],
        ['sunburst'],
        ['clusteredColumn', 'paretoLine'],
        ['funnel'],
    ]);
    expect(series[3]?.map((item) => item.axisIds)).toEqual([
        [{ source: 'val', value: 1 }],
        [{ source: 'val', value: 2 }],
    ]);
    expect(parts[3]?.chart?.plotArea.axes.map((axis) => axis.id)).toEqual([0, 1, 2]);
});

it('读取 Excel 三维柱形图的底面、两面墙及系列和点的图片选项', () => {
    const wb = openWorkbook(loadFixture('excel-native/drawing/chart-surfaces.xlsx'));
    const chart = wb.worksheetAt(0)?.parts.charts()[0]?.chart;
    expect(chart?.floor).toMatchObject({
        thickness: 7,
        spPr: { fill: { type: 'blipFill' } },
        pictureOptions: { pictureFormat: 'stretch' },
    });
    expect(chart?.sideWall).toMatchObject({
        thickness: 4,
        spPr: { fill: { type: 'solidFill', color: { val: '54A2BE' } } },
    });
    expect(chart?.backWall).toMatchObject({
        thickness: 12,
        spPr: { fill: { type: 'solidFill', color: { val: 'D2E7EE' } } },
    });
    const plot = chart?.plotArea.charts[0];
    expect(plot?.type).toBe('bar3DChart');
    expect(plot?.ser[0]).toMatchObject({
        pictureOptions: {
            applyToFront: undefined,
            applyToSides: false,
            applyToEnd: undefined,
            pictureFormat: 'stackScale',
            pictureStackUnit: undefined,
        },
        dPts: [
            {
                idx: 1,
                pictureOptions: { applyToSides: false, applyToEnd: false, pictureFormat: 'stack' },
            },
        ],
    });
});

it('区分 Excel 透视图中整个系列与单个数据点的格式和标签索引', () => {
    const wb = openWorkbook(loadFixture('excel-native/drawing/pivot-chart-formats.xlsx'));
    const part = wb.worksheet('Sales')?.parts.charts()[0];
    expect(part?.pivotSource?.fmtId).toBe(0);
    expect(part?.chart.pivotFmts).toMatchObject([
        {
            idx: 0,
            spPr: { fill: { type: 'solidFill', color: { type: 'srgbClr', val: '2B7E58' } } },
            marker: { symbol: 'none' },
            dLbl: { idx: 0, delete: true },
        },
        {
            idx: 1,
            spPr: { fill: { type: 'solidFill', color: { type: 'srgbClr', val: 'CE4E21' } } },
            marker: undefined,
            dLbl: { idx: 0, showVal: true },
        },
    ]);
});

describe('Excel 自定义视图', () => {
    it('读取 Excel 重存的 401% 缩放声明', () => {
        const wb = openWorkbook(loadFixture('excel-resaved/workbook/custom-view-scale.xlsx'));
        const guid = wb.parts.workbook.customWorkbookViews.find((v) => v.name === 'Detail')?.guid;
        const views = wb.worksheet('Summary')?.parts.worksheet.customSheetViews;
        expect(views?.find((v) => v.guid === guid)?.scale).toBe(401);
    });

    it('分别读取工作簿、工作表与图表工作表的声明', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/custom-views.xlsx'));
        const views = wb.parts.workbook.customWorkbookViews;
        expect(views).toMatchObject([
            { name: 'Detail', activeSheetId: 1, showSheetTabs: false, includePrintSettings: false },
            {
                name: 'Summary',
                activeSheetId: 4,
                showSheetTabs: undefined,
                includePrintSettings: undefined,
            },
        ]);
        expect(wb.worksheet('Summary')?.parts.worksheet.customSheetViews).toMatchObject([
            {
                guid: views[0]?.guid,
                scale: 135,
                hiddenRows: true,
                showGridLines: false,
                pane: { ySplit: 1, state: 'frozenSplit' },
                selection: { activeCell: 'B3', sqref: 'B3:D5' },
                pageMargins: undefined,
            },
            { guid: views[1]?.guid, pageMargins: { left: 0.7 } },
        ]);
        expect(wb.worksheet('HiddenSheet')?.parts.worksheet.customSheetViews[0]?.state).toBe(
            'hidden',
        );
        expect(wb.worksheet('VeryHiddenSheet')?.parts.worksheet.customSheetViews[0]?.state).toBe(
            'veryHidden',
        );
        expect(wb.chartsheet('ChartTab')?.parts.chartsheet.customSheetViews).toMatchObject([
            { guid: views[0]?.guid, zoomToFit: true, pageSetup: undefined },
            {
                guid: views[1]?.guid,
                scale: 121,
                pageSetup: { orientation: 'landscape', draft: true },
                headerFooter: { oddHeader: '&CChart Header' },
            },
        ]);
    });
    it('保留视图内的分页、打印和筛选设置', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/custom-view-report.xlsx'));
        const [view] = wb.worksheet('Summary')?.parts.worksheet.customSheetViews ?? [];
        expect(view).toMatchObject({
            filter: true,
            showAutoFilter: true,
            printArea: true,
            showPageBreaks: true,
            rowBreaks: { brk: [{ id: 10 }] },
            colBreaks: { brk: [{ id: 5 }] },
            printOptions: { gridLines: true },
            pageSetup: { orientation: 'portrait' },
            headerFooter: { oddHeader: '&CSales' },
            autoFilter: { ref: 'G1:H4', filterColumns: [{ colId: 0 }] },
        });
    });
});

it('切片器成员选中状态独立于交叉筛选后是否有数据', () => {
    const wb = openWorkbook(loadFixture('excel-resaved/workbook/slicers-sort.xlsx'));
    const [region, product] = wb.parts.slicerCaches();
    expect(region).toMatchObject({
        name: '切片器_Region',
        sourceName: 'Region',
        pivotTables: [{ tabId: 1, name: '数据透视表1' }],
        data: {
            type: 'tabular',
            pivotCacheId: 1020427277,
            sortOrder: 'descending',
            customListSort: false,
            showMissing: false,
            crossFilter: 'showItemsWithNoData',
            items: {
                count: 3,
                i: [
                    { x: 0, s: true, nd: undefined },
                    { x: 2, s: true, nd: true },
                    { x: 1, s: true, nd: true },
                ],
            },
        },
    });
    expect(product).toMatchObject({
        sourceName: 'Product',
        data: {
            type: 'tabular',
            pivotCacheId: 1020427277,
            sortOrder: undefined,
            items: {
                count: 2,
                i: [
                    { x: 1, s: undefined },
                    { x: 0, s: true },
                ],
            },
        },
    });
    expect(wb.worksheetAt(0)?.cell('C12').value).toBe(5);
    expect(
        openWorkbook(
            loadFixture('excel-native/workbook/pivot-cache-references.xlsx'),
        ).parts.slicerCaches(),
    ).toEqual([]);
});
it('Excel 表格切片器没有透视缓存数据', () => {
    const [cache] = openWorkbook(
        loadFixture('excel-native/workbook/slicers-table.xlsx'),
    ).parts.slicerCaches();
    expect(cache).toMatchObject({
        name: '切片器_Product',
        sourceName: 'Product',
        data: undefined,
        pivotTables: [],
        extLst: [{ type: 'tableSlicerCache', tableId: 1, column: 2, sortOrder: undefined }],
    });
});

it.each([
    'excel-native/styles/fonts.xlsx',
    'excel-native/workbook/slicers-table.xlsx',
    'excel-resaved/workbook/slicers-display.xlsx',
])('读取 %s 的默认样式声明，不根据视图补出自定义样式', (file) => {
    const styles = openWorkbook(loadFixture(file)).parts.styles();
    expect(styles?.extLst).toEqual([
        {
            type: 'slicerStyles',
            uri: '{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}',
            defaultSlicerStyle: 'SlicerStyleLight1',
            slicerStyles: [],
        },
        {
            type: 'timelineStyles',
            uri: '{9260A510-F301-46a8-8635-F512D64BE5F5}',
            defaultTimelineStyle: 'TimeSlicerStyleLight1',
            timelineStyles: [],
        },
    ]);
});
it('按需读取样式表时报告已知扩展缺少默认名称', () => {
    const parts = unzipSync(loadFixture('excel-native/styles/fonts.xlsx'));
    const styles = parts['xl/styles.xml'];
    if (!styles) throw new Error('缺少样式表');
    parts['xl/styles.xml'] = strToU8(
        strFromU8(styles).replace('defaultTimelineStyle="TimeSlicerStyleLight1"', ''),
    );
    const wb = openWorkbook(zipSync(parts));
    expect(() => wb.parts.styles()).toThrowError(
        expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/styles.xml' }),
    );
});

it('普通透视表关闭交叉筛选后仍保留无数据标记，未绑定前缀仍拒绝', () => {
    const files = unzipSync(loadFixture('excel-native/workbook/slicers-pivot.xlsx'));
    const path = 'xl/slicerCaches/slicerCache1.xml';
    const xml = files[path];
    if (!xml) throw new Error(path);
    const modified = strFromU8(xml)
        .replace('<tabular ', '<tabular crossFilter="none" ')
        .replace('<i x="0"', '<i nd="1" x="0"');
    files[path] = strToU8(modified);
    const wb = openWorkbook(zipSync(files));
    expect(wb.worksheet('Sales')?.parts.slicers()[0]?.slicers).toHaveLength(2);
    expect(wb.parts.slicerCaches()[0]?.data).toMatchObject({
        type: 'tabular',
        crossFilter: 'none',
        items: {
            i: [
                { x: 0, s: true, nd: true },
                { x: 2, nd: undefined },
                { x: 1, nd: undefined },
            ],
        },
    });
    expect(wb.diagnostics()).toEqual([]);
    files[path] = strToU8(modified.replace('nd="1"', 'unbound:nd="1"'));
    expect(() => openWorkbook(zipSync(files)).parts.slicerCaches()).toThrowError(/unbound/i);
});

it('区分工作簿的空 x14 属性、x15 图表跟踪与兼容版本', () => {
    const book = openWorkbook(loadFixture('excel-native/workbook/slicers-pivot.xlsx')).parts
        .workbook;
    expect(book.extLst.find((e) => e.type === 'x14WorkbookPr')).toMatchObject({
        defaultImageDpi: undefined,
        discardImageEditData: undefined,
        accuracyVersion: undefined,
    });
    expect(book.extLst.find((e) => e.type === 'x15WorkbookPr')?.chartTrackingRefBase).toBe(true);
    expect(book.extLst.find((e) => e.type === 'workbookCompatibilityVersion')).toMatchObject({
        setVersion: 2,
        warnBelowVersion: undefined,
    });
    expect(book.extLst.find((e) => e.type === 'slicerCaches')?.slicerCaches).toHaveLength(2);
    const saved = openWorkbook(loadFixture('excel-resaved/workbook/workbook-properties.xlsx')).parts
        .workbook;
    expect(saved.extLst.find((e) => e.type === 'x14WorkbookPr')).toMatchObject({
        defaultImageDpi: 150,
        discardImageEditData: true,
        accuracyVersion: 1,
    });
    expect(saved.extLst.find((e) => e.type === 'x15WorkbookPr')?.chartTrackingRefBase).toBe(true);
    expect(saved.extLst.find((e) => e.type === 'workbookCompatibilityVersion')?.setVersion).toBe(2);
});

it.each([330, 32767])('读取 Excel 重存的 defaultImageDpi=%i', (dpi) => {
    const wb = openWorkbook(loadFixture(`excel-resaved/workbook/default-image-dpi-${dpi}.xlsx`));
    const props = wb.parts.workbook.extLst.find((e) => e.type === 'x14WorkbookPr');
    expect(props?.defaultImageDpi).toBe(dpi);
});

describe('Excel 文件共享设置', () => {
    function workbook(kind: string) {
        return openWorkbook(loadFixture(`excel-native/workbook/file-sharing-${kind}.xlsx`)).parts
            .workbook;
    }
    it('单独读取只读建议与用户名，省略的验证属性保持缺失', () => {
        expect(workbook('recommended').fileSharing).toMatchObject({
            readOnlyRecommended: true,
            userName: undefined,
            hashValue: undefined,
        });
        expect(workbook('user').fileSharing).toMatchObject({
            readOnlyRecommended: undefined,
            userName: 'fixture',
            reservationPassword: undefined,
            hashValue: undefined,
        });
    });
    it('修改密码的验证属性与工作簿结构保护分开读取', () => {
        const part = workbook('reserved');
        expect(part.fileSharing).toMatchObject({
            userName: 'fixture',
            algorithmName: 'SHA-512',
            spinCount: 100000,
            hashValue: expect.stringMatching(/^[A-Za-z0-9+/]{86}==$/),
            saltValue: expect.stringMatching(/^[A-Za-z0-9+/]{22}==$/),
            readOnlyRecommended: undefined,
            reservationPassword: undefined,
        });
        expect(part.workbookProtection).toBeUndefined();
    });
    it('打开工作簿时即报告非法共享属性', () => {
        const entries = unzipSync(
            loadFixture('excel-native/workbook/file-sharing-recommended.xlsx'),
        );
        const path = 'xl/workbook.xml';
        const original = entries[path];
        if (!original) throw new Error('Missing workbook.xml');
        entries[path] = strToU8(
            strFromU8(original).replace('readOnlyRecommended="1"', 'readOnlyRecommended="2"'),
        );
        expect(() => openWorkbook(zipSync(entries))).toThrow(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path: `/${path}` }),
        );
    });
});

it.each([0, -1])('跨表条件格式保留显式优先级 %i 并作为独立规则列出', (priority) => {
    const entries = unzipSync(loadFixture('excel-native/worksheet/x14-differential-formats.xlsx'));
    const path = 'xl/worksheets/sheet1.xml';
    const original = entries[path];
    if (!original) throw new Error('缺少工作表');
    entries[path] = strToU8(strFromU8(original).replace('priority="2"', `priority="${priority}"`));
    const ws = openWorkbook(zipSync(entries)).worksheetAt(0);
    expect(ws?.parts.worksheet.diagnostics).toEqual([]);
    expect(ws?.conditionalFormattings()).toMatchObject([
        { source: 'standard', rules: [{ priority: 1 }] },
        { source: 'x14', rules: [{ priority, partModel: { priority } }] },
    ]);
    expect(ws?.cell('B1').conditionalFormattings()[0]).toBe(ws?.conditionalFormattings()[1]);
});

it('标准公式按 dxfId 引用样式表，跨表公式直接携带 x14:dxf', () => {
    const wb = openWorkbook(loadFixture('excel-native/worksheet/x14-differential-formats.xlsx'));
    const ws = wb.worksheet('Scales')?.parts.worksheet;
    const ext = ws?.extLst[0];
    if (ext?.type !== 'conditionalFormattings') throw new Error('缺少条件格式扩展');
    expect(ws?.conditionalFormattings).toMatchObject([
        {
            sqref: 'A1:A5',
            cfRules: [{ type: 'expression', dxfId: 1, formulas: ['A1>0'] }],
        },
    ]);
    const rule = ext.conditionalFormattings[0]?.cfRules[0];
    expect(rule).toMatchObject({
        type: 'expression',
        priority: 2,
        stopIfTrue: true,
        f: ['B1>Bounds!$B$1'],
        dxf: {
            font: { b: true, i: false, color: { rgb: 'FF123456' } },
            numFmt: { numFmtId: 176, formatCode: '0.000%' },
            fill: { patternFill: { bgColor: { rgb: 'FFFFE080' } } },
        },
    });
    expect(rule).not.toHaveProperty('dxfId');
    const standard = wb.parts.styles()?.dxfs[1];
    expect(rule?.dxf).toStrictEqual(standard);
    expect(rule?.dxf).not.toBe(standard);
});

it('内联差量格式保留六个样式分量、双操作数规则和空声明', () => {
    const facade = openWorkbook(
        loadFixture('excel-resaved/worksheet/x14-inline-dxfs.xlsx'),
    ).worksheet('Scales');
    const ws = facade?.parts.worksheet;
    const style = facade?.cell('B1').conditionalFormattings()[0]?.rules[0]?.style();
    expect(style?.numFmt).toMatchObject({ id: 176, formatCode: '0.0000' });
    expect(style?.border?.bottom?.color?.rgb).toBe('00AA00');
    expect(facade?.cell('C1').conditionalFormattings()[0]?.rules[0]?.formulas).toEqual([
        'Bounds!$A$1',
        'Bounds!$C$1',
    ]);
    expect(facade?.cell('D1').conditionalFormattings()[0]?.rules[0]?.style()).toMatchObject({
        font: undefined,
        numFmt: undefined,
    });
    const ext = ws?.extLst[0];
    if (ext?.type !== 'conditionalFormattings') throw new Error('缺少条件格式扩展');
    const bgColor = { theme: 5, tint: 0.39997558519241921 };
    expect(ext.conditionalFormattings).toMatchObject([
        {
            sqref: { text: 'B1:B5' },
            cfRules: [
                {
                    type: 'expression',
                    priority: 2,
                    dxf: {
                        font: { b: true, i: true, color: { rgb: 'FF123456' } },
                        numFmt: { numFmtId: 176, formatCode: '0.0000' },
                        fill: { patternFill: { bgColor } },
                        alignment: { horizontal: 'center', wrapText: true },
                        border: { bottom: { style: 'thin', color: { rgb: 'FF00AA00' } } },
                        protection: { locked: false, hidden: true },
                    },
                },
            ],
        },
        {
            sqref: { text: 'C1:C5' },
            cfRules: [
                {
                    type: 'cellIs',
                    operator: 'between',
                    f: ['Bounds!$A$1', 'Bounds!$C$1'],
                    dxf: { font: undefined, fill: { patternFill: { bgColor } } },
                },
            ],
        },
        {
            sqref: { text: 'D1:D5' },
            cfRules: [{ type: 'expression', dxf: { font: undefined, fill: undefined } }],
        },
    ]);
});

it('区分标准交通灯、x14 星级和五格方框', () => {
    const facade = openWorkbook(loadFixture('excel-native/worksheet/x14-icon-sets.xlsx')).worksheet(
        'Icons',
    );
    const sheet = facade?.parts.worksheet;
    expect(facade?.conditionalFormattings().map((b) => b.source)).toEqual([
        'standard',
        'x14',
        'x14',
    ]);
    expect(facade?.cell('B1').conditionalFormattings()[0]?.rules[0]).toMatchObject({
        source: 'x14',
        type: 'iconSet',
        partModel: { iconSet: { iconSet: '3Stars' } },
    });
    expect(sheet?.conditionalFormattings).toMatchObject([
        {
            sqref: 'A1:A5',
            cfRules: [{ priority: 1, type: 'iconSet', iconSet: { iconSet: undefined } }],
        },
    ]);
    const ext = sheet?.extLst[0];
    if (ext?.type !== 'conditionalFormattings') throw new Error('缺少 x14 图标集');
    expect(ext.conditionalFormattings).toMatchObject([
        {
            sqref: { text: 'B1:B5' },
            cfRules: [
                {
                    priority: 2,
                    type: 'iconSet',
                    iconSet: {
                        iconSet: '3Stars',
                        reverse: true,
                        showValue: false,
                        custom: undefined,
                        cfIcons: [],
                        cfvos: [
                            { type: 'percent', f: '0' },
                            { type: 'percent', f: '33' },
                            { type: 'percent', f: '67' },
                        ],
                    },
                },
            ],
        },
        {
            sqref: { text: 'C1:C5' },
            cfRules: [
                {
                    priority: 3,
                    type: 'iconSet',
                    iconSet: {
                        iconSet: '5Boxes',
                        reverse: undefined,
                        showValue: undefined,
                        cfvos: [{ f: '0' }, { f: '20' }, { f: '40' }, { f: '60' }, { f: '80' }],
                    },
                },
            ],
        },
    ]);
});

it('读取 Excel 重存的混合图标与严格大于阈值', () => {
    const sheet = openWorkbook(
        loadFixture('excel-resaved/worksheet/x14-custom-icons.xlsx'),
    ).worksheet('Icons')?.parts.worksheet;
    const ext = sheet?.extLst[0];
    if (ext?.type !== 'conditionalFormattings') throw new Error('缺少自定义图标');
    expect(ext.conditionalFormattings[0]?.cfRules[0]?.iconSet).toMatchObject({
        iconSet: '3Triangles',
        custom: true,
        showValue: false,
        cfvos: [{ gte: undefined }, { gte: false, f: '33' }, { gte: undefined }],
        cfIcons: [
            { iconSet: 'NoIcons', iconId: 0 },
            { iconSet: '3Triangles', iconId: 1 },
            { iconSet: '3Stars', iconId: 2 },
        ],
    });
});

it('区分股价图的空样式和折线图的显式涨跌柱与线条颜色', () => {
    const wb = openWorkbook(loadFixture('excel-native/drawing/chart-up-down-bars.xlsx'));
    const charts = wb.worksheetAt(0)?.parts.charts();
    expect(charts?.[0]?.chart.plotArea.charts[0]).toMatchObject({
        type: 'stockChart',
        dropLines: undefined,
        hiLowLines: { spPr: undefined },
        upDownBars: { gapWidth: 150, upBars: { spPr: undefined }, downBars: { spPr: undefined } },
    });
    expect(charts?.[1]?.chart.plotArea.charts[0]).toMatchObject({
        type: 'lineChart',
        dropLines: { spPr: { ln: { fill: { type: 'solidFill', color: { val: '305C9B' } } } } },
        hiLowLines: { spPr: { ln: { fill: { type: 'solidFill', color: { val: '75448C' } } } } },
        upDownBars: {
            gapWidth: 72,
            upBars: { spPr: undefined },
            downBars: { spPr: { fill: { type: 'solidFill', color: { val: 'B93F33' } } } },
        },
    });
});

it('色阶保留目标区域上显式为假的 adjust', () => {
    const files = unzipSync(loadFixture('excel-native/worksheet/x14-color-scales.xlsx'));
    const path = 'xl/worksheets/sheet1.xml';
    const xml = files[path];
    if (!xml) throw new Error(path);
    files[path] = strToU8(
        strFromU8(xml).replace('<xm:sqref>', '<xm:sqref adjusted="1" adjust="0">'),
    );
    const wb = openWorkbook(zipSync(files));
    expect(wb.worksheet('Scales')?.parts.worksheet.extLst[0]).toMatchObject({
        conditionalFormattings: [{ sqref: { text: 'D1:D5', adjusted: true, adjust: false } }],
    });
    expect(wb.diagnostics()).toEqual([]);
});

it('同表和跨表的色阶规则分别进入标准节点和 x14 扩展', () => {
    const sheet = openWorkbook(
        loadFixture('excel-native/worksheet/x14-color-scales.xlsx'),
    ).worksheet('Scales')?.parts.worksheet;
    expect(sheet?.conditionalFormattings).toMatchObject([
        {
            sqref: 'A1:A5',
            cfRules: [{ priority: 1, colorScale: { cfvos: [{ type: 'min' }, { type: 'max' }] } }],
        },
        {
            sqref: 'B1:B5',
            cfRules: [
                {
                    priority: 2,
                    colorScale: {
                        cfvos: [
                            { type: 'min' },
                            { type: 'percentile', val: '50' },
                            { type: 'max' },
                        ],
                    },
                },
            ],
        },
        { sqref: 'C1:C5', cfRules: [{ priority: 3, formulas: ['C1>0'] }] },
    ]);
    const ext = sheet?.extLst[0];
    if (ext?.type !== 'conditionalFormattings') throw new Error('缺少 x14 条件格式');
    expect(ext.uri).toBe('{78C0D931-6437-407d-A8EE-F0AAD7539E65}');
    expect(ext.conditionalFormattings).toMatchObject([
        {
            sqref: { text: 'D1:D5' },
            cfRules: [
                {
                    type: 'colorScale',
                    priority: 4,
                    activePresent: true,
                    f: ['D1>Bounds!$A$1'],
                    colorScale: {
                        cfvos: [
                            { type: 'min', f: undefined },
                            { type: 'percentile', f: '50' },
                            { type: 'max', f: undefined },
                        ],
                        colors: [{ rgb: 'FFF8696B' }, { rgb: 'FFFFEB84' }, { rgb: 'FF63BE7B' }],
                    },
                },
            ],
        },
    ]);
});

it('x14 两色色阶的数值和百分比与三色色阶的跨表阈值保留原文和颜色顺序', () => {
    const sheet = openWorkbook(
        loadFixture('excel-resaved/worksheet/x14-scale-thresholds.xlsx'),
    ).worksheet('Scales')?.parts.worksheet;
    const ext = sheet?.extLst[0];
    if (ext?.type !== 'conditionalFormattings') throw new Error('缺少 x14 条件格式');
    const theme = { theme: 4, tint: -0.249977111117893 };
    expect(ext.conditionalFormattings).toMatchObject([
        {
            sqref: { text: 'C1:C5' },
            cfRules: [
                {
                    f: ['C1>Bounds!$A$1'],
                    colorScale: {
                        cfvos: [
                            { type: 'num', f: '-10' },
                            { type: 'percent', f: '95' },
                        ],
                        colors: [theme, { rgb: 'FF63BE7B' }],
                    },
                },
            ],
        },
        {
            sqref: { text: 'D1:D5' },
            cfRules: [
                {
                    f: ['D1>Bounds!$A$1'],
                    colorScale: {
                        cfvos: ['A', 'B', 'C'].map((col) => ({
                            type: 'formula',
                            f: `Bounds!$${col}$1`,
                        })),
                        colors: [{ rgb: 'FFF8696B' }, { rgb: 'FFFFEB84' }, theme],
                    },
                },
            ],
        },
    ]);
});

describe('Excel 工作表合并计算', () => {
    it('按需读取合并计算所在的工作表时拒绝冲突的来源', () => {
        const parts = unzipSync(loadFixture('excel-native/worksheet/data-consolidate-links.xlsx'));
        const path = 'xl/worksheets/sheet2.xml';
        const xml = strFromU8(parts[path] ?? new Uint8Array());
        parts[path] = strToU8(xml.replace('<dataRef ref=', '<dataRef name="Sales" ref='));
        const wb = openWorkbook(zipSync(parts));
        expect(wb.worksheet('NoMerge')?.parts.worksheet.dataConsolidate).toBeUndefined();
        expect(() => wb.worksheet('Merges')).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET', path: `/${path}` }),
        );
    });

    it('按工作表读取标签、链接选项和来源', () => {
        const wb = openWorkbook(loadFixture('excel-native/worksheet/data-consolidate-links.xlsx'));
        expect(wb.worksheet('NoMerge')?.parts.worksheet.dataConsolidate).toBeUndefined();
        expect(wb.worksheet('Merges')?.parts.worksheet.dataConsolidate).toStrictEqual({
            function: 'average',
            topLabels: true,
            leftLabels: true,
            startLabels: undefined,
            link: true,
            dataRefs: {
                count: 2,
                items: [
                    { sheet: 'NoMerge', ref: 'D1:E3', name: undefined, rId: undefined },
                    { sheet: 'NoMerge', ref: 'G1:H3', name: undefined, rId: undefined },
                ],
            },
        });
    });

    it('分别保留指向同一区域的坐标和名称，不补默认函数', () => {
        const wb = openWorkbook(loadFixture('excel-native/workbook/defined-names.xlsx'));
        expect(wb.worksheet('Data')?.parts.worksheet.dataConsolidate).toBeUndefined();
        const copy = openWorkbook(
            loadFixture('excel-native/worksheet/data-consolidate-names.xlsx'),
        );
        expect(copy.worksheet('Data')?.parts.worksheet.dataConsolidate).toStrictEqual({
            function: undefined,
            topLabels: undefined,
            leftLabels: undefined,
            startLabels: undefined,
            link: undefined,
            dataRefs: {
                count: 2,
                items: [
                    { sheet: 'Data', ref: 'A2:A3', name: undefined, rId: undefined },
                    { sheet: undefined, ref: undefined, name: 'SalesTotal', rId: undefined },
                ],
            },
        });
    });
});

describe('自定义视图的错误时机', () => {
    function badGuid(path: string) {
        const files = unzipSync(loadFixture('excel-native/workbook/custom-views.xlsx'));
        const source = strFromU8(files[path] ?? new Uint8Array());
        files[path] = strToU8(
            source.replace(/(<custom(?:Workbook|Sheet)View [^>]*guid=")[^"]+/, '$1bad'),
        );
        return zipSync(files);
    }

    it('打开工作簿时校验工作簿视图', () => {
        expect(() => openWorkbook(badGuid('xl/workbook.xml'))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKBOOK', path: '/xl/workbook.xml' }),
        );
    });

    it('按需加载时只校验当前页签', () => {
        const wb = openWorkbook(badGuid('xl/worksheets/sheet1.xml'));
        expect(wb.chartsheet('ChartTab')?.parts.chartsheet.customSheetViews).toHaveLength(2);
        expect(() => wb.worksheet('Summary')).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
        const other = openWorkbook(badGuid('xl/chartsheets/sheet1.xml'));
        expect(other.worksheet('Summary')?.parts.worksheet.customSheetViews).toHaveLength(2);
        expect(() => other.chartsheet('ChartTab')).toThrowError(
            expect.objectContaining({
                code: 'INVALID_CHARTSHEET',
                path: '/xl/chartsheets/sheet1.xml',
            }),
        );
    });
});

describe('Excel 模拟分析方案', () => {
    const fixture = 'excel-native/worksheet/scenarios.xlsx';
    it('保留两个方案各自的保护标记、格式编号及带前导零的输入', () => {
        const sheet = openWorkbook(loadFixture(fixture)).worksheet('Data')?.parts.worksheet;
        expect(sheet?.scenarios).toMatchObject({
            current: 1,
            show: undefined,
            sqref: undefined,
            items: [
                {
                    name: 'Trial',
                    locked: true,
                    hidden: undefined,
                    count: 2,
                    user: 'fixture',
                    comment: 'Plan A',
                    inputCells: [
                        { r: 'A2', val: '0.25', numFmtId: 10 },
                        { r: 'A3', val: '0012' },
                    ],
                },
                {
                    name: 'Higher',
                    locked: undefined,
                    hidden: true,
                    count: 2,
                    user: 'fixture',
                    comment: 'Plan B',
                    inputCells: [
                        { r: 'A2', val: '0.6', numFmtId: undefined },
                        { r: 'A3', val: '0099' },
                    ],
                },
            ],
        });
    });

    it('首次访问工作表时才报告输入值缺失', () => {
        const entries = unzipSync(loadFixture(fixture));
        const path = 'xl/worksheets/sheet1.xml';
        const original = entries[path];
        if (!original) throw new Error('Missing sheet1.xml');
        entries[path] = strToU8(strFromU8(original).replace('val="0012"', ''));
        const wb = openWorkbook(zipSync(entries));
        expect(() => wb.worksheet('Data')).toThrow(
            expect.objectContaining({ code: 'INVALID_WORKSHEET', path: `/${path}` }),
        );
    });
});

it('原生瀑布图保留空小计，直方图区分省略的分箱参数和重存后的分箱数', () => {
    const layout = (name: string) =>
        openWorkbook(loadFixture(name)).worksheetAt(0)?.parts.chartExs()[0]?.chart?.plotArea
            .plotAreaRegion.series[0]?.layoutPr;
    expect(layout('excel-native/drawing/chartex-waterfall.xlsx')?.subtotals).toEqual([]);
    expect(layout('excel-native/drawing/chartex-mixed.xlsx')?.binning).toMatchObject({
        intervalClosed: 'r',
        binCount: undefined,
        binSize: undefined,
    });
    expect(layout('excel-resaved/drawing/chartex-bin-count.xlsx')?.binning).toMatchObject({
        intervalClosed: 'r',
        binCount: { source: 'val', value: 5 },
    });
});

it('五种原生图表分别保留箱形图统计、树状图标签、排列图的分箱与缺失布局', () => {
    const parts = openWorkbook(loadFixture('excel-native/drawing/chartex-series.xlsx')).worksheetAt(
        0,
    )?.parts;
    const layouts = parts
        ?.chartExs()
        .map((p) => p.chart?.plotArea.plotAreaRegion.series.map((s) => s.layoutPr));
    expect(layouts).toMatchObject([
        [
            {
                visibility: {
                    meanLine: false,
                    meanMarker: true,
                    nonoutliers: false,
                    outliers: true,
                    connectorLines: undefined,
                },
                statistics: { quartileMethod: 'exclusive' },
            },
        ],
        [{ parentLabelLayout: 'overlapping' }],
        [undefined],
        [{ binning: { intervalClosed: 'r' } }, undefined],
        [undefined],
    ]);
});

it('ChartEx 系列的数据标签保留显式开关、省略的位置和隐藏索引', () => {
    const labels = (name: string) =>
        openWorkbook(loadFixture(`excel-native/drawing/chartex-${name}.xlsx`))
            .worksheetAt(0)
            ?.parts.chartExs()
            .flatMap(
                (part) => part.chart?.plotArea.plotAreaRegion.series.map((s) => s.dataLabels) ?? [],
            );
    const category = { seriesName: false, categoryName: true, value: false };
    const value = { seriesName: false, categoryName: false, value: true };
    expect(labels('series')).toMatchObject([
        undefined,
        { pos: 'inEnd', visibility: category },
        { pos: 'ctr', visibility: category },
        undefined,
        undefined,
        { pos: undefined, visibility: value },
    ]);
    expect(labels('waterfall')).toMatchObject([
        { pos: 'outEnd', visibility: value, separator: undefined, hiddenIndices: [] },
    ]);
    expect(labels('data-labels')).toMatchObject([
        {
            pos: 'outEnd',
            visibility: { ...value, categoryName: true },
            separator: ' | ',
            labels: [],
            hiddenIndices: [1],
        },
    ]);
});

it('ChartEx 数值轴保留标题、千位单位、空单位标签、主次刻度线和轴线宽度', () => {
    const parts = openWorkbook(
        loadFixture('excel-native/drawing/chartex-axis-settings.xlsx'),
    ).worksheetAt(0)?.parts;
    expect(parts?.chartExs()[0]?.chart?.plotArea.axes).toMatchObject([
        { id: 0, catScaling: { gapWidth: 0.5 }, title: undefined, tickLabels: { extLst: [] } },
        {
            id: 1,
            title: { tx: { txData: { v: 'Sales' } } },
            units: { unit: 'thousands', unitsLabel: { tx: undefined, extLst: [] } },
            majorGridlines: { spPr: undefined },
            minorGridlines: { spPr: undefined },
            majorTickMarks: { type: 'out' },
            minorTickMarks: { type: 'cross' },
            tickLabels: { extLst: [] },
            spPr: { ln: { w: 28575 } },
        },
    ]);
});

it('排列图第三根轴独立声明百分比单位，漏斗图保留原始轴编号', () => {
    const parts = openWorkbook(loadFixture('excel-native/drawing/chartex-series.xlsx'))
        .worksheetAt(0)
        ?.parts.chartExs();
    expect(parts?.[3]?.chart?.plotArea.axes[2]).toMatchObject({
        id: 2,
        valScaling: { min: 0, max: 1 },
        units: { unit: 'percentage', unitsLabel: undefined },
    });
    expect(parts?.[4]?.chart?.plotArea.axes).toMatchObject([{ id: 1, tickLabels: { extLst: [] } }]);
});

it('按原生瀑布图的声明位置读取六处线宽，区分系列与单点', () => {
    const wb = openWorkbook(loadFixture('excel-native/drawing/chartex-line-settings.xlsx'));
    const part = wb.worksheetAt(0)?.parts.chartExs()[0];
    expect(part).toMatchObject({
        spPr: { ln: { w: 38100 } },
        chart: {
            title: { spPr: { ln: { w: 25400 } } },
            legend: { spPr: { ln: { w: 31750 } } },
            plotArea: {
                spPr: undefined,
                plotAreaRegion: {
                    plotSurface: { spPr: { ln: { w: 12700 } } },
                    series: [
                        {
                            spPr: { ln: { w: 19050 } },
                            dataPts: [{ idx: 1, spPr: { ln: { w: 28575 } } }],
                            dataLabels: { pos: 'outEnd' },
                        },
                    ],
                },
            },
        },
    });
});

describe('从普通图表和 ChartEx 按需读取样式与配色', () => {
    const mixed = 'excel-native/drawing/chartex-mixed.xlsx';
    const relPath = 'xl/charts/_rels/chartEx1.xml.rels';
    const target = 'xl/charts/colors1.xml';
    const relType = 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle';

    function getCharts(bytes = loadFixture(mixed)) {
        const wb = openWorkbook(bytes);
        const parts = wb.worksheetAt(0)?.parts;
        const line = parts?.charts()[0];
        const histogram = parts?.chartExs()[0];
        if (!line || !histogram) throw new Error('缺少折线图或直方图');
        return { wb, line, histogram };
    }

    function variant(edit: (entries: Record<string, Uint8Array>, rels: string) => void) {
        const entries = unzipSync(loadFixture(mixed));
        const rel = entries[relPath];
        if (!rel) throw new Error('缺少 ChartEx 关系');
        edit(entries, strFromU8(rel));
        return getCharts(zipSync(entries));
    }

    it('按宿主查找 2011 关系，独立保留图表颜色与变体', () => {
        const { wb, line, histogram } = getCharts();
        expect(wb.parts.chartColorStyle(line)).toBeUndefined();
        const palette = wb.parts.chartColorStyle(histogram);
        expect(wb.parts.chartColorStyle(histogram)).toBe(palette);
        expect(palette).toMatchObject({ path: `/${target}`, meth: 'cycle', id: 10 });
        expect(palette?.colors.map((c) => c.type === 'schemeClr' && c.val)).toEqual([
            'accent1',
            'accent2',
            'accent3',
            'accent4',
            'accent5',
            'accent6',
        ]);
        expect(palette?.variations).toHaveLength(9);
        expect(palette?.variations[0]?.transforms).toEqual([]);
        expect(palette?.variations[2]?.transforms).toEqual([
            { type: 'lumMod', val: 80000 },
            { type: 'lumOff', val: 20000 },
        ]);
        expect(() => wb.parts.chartColorStyle(getCharts().histogram)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: histogram.path }),
        );
    });

    it('来自不同图表的 2011 和 2012 关系共享同一目标，路径不依赖文件名', () => {
        const { wb, line, histogram } = variant((entries, rels) => {
            const colors = entries[target];
            if (!colors) throw new Error('缺少配色部件');
            entries['xl/charts/custom.xml'] = colors;
            delete entries[target];
            const types = entries['[Content_Types].xml'];
            if (!types) throw new Error('缺少内容类型');
            entries['[Content_Types].xml'] = strToU8(
                strFromU8(types).replace('colors1.xml', 'custom.xml'),
            );
            entries[relPath] = strToU8(rels.replace('colors1.xml', 'custom.xml'));
            entries['xl/charts/_rels/chart1.xml.rels'] = strToU8(
                `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="color" Type="${relType.replace('/2011/', '/2012/')}" Target="custom.xml"/></Relationships>`,
            );
        });
        const palette = wb.parts.chartColorStyle(line);
        expect(palette?.path).toBe('/xl/charts/custom.xml');
        expect(wb.parts.chartColorStyle(histogram)).toBe(palette);
    });

    it('同一张表内的五份配色即使同名同值也各按路径缓存', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/chartex-series.xlsx'));
        const palettes =
            wb
                .worksheetAt(0)
                ?.parts.chartExs()
                .map((chart) => wb.parts.chartColorStyle(chart)) ?? [];
        expect(new Set(palettes).size).toBe(5);
        expect(palettes.map((p) => p?.id)).toEqual([10, 10, 10, 10, 10]);
    });

    it('不按文件名或关系地址后缀猜测配色', () => {
        const { wb, histogram } = variant((entries, rels) => {
            entries[relPath] = strToU8(rels.replace(relType, 'urn:other/chartColorStyle'));
        });
        expect(wb.parts.chartColorStyle(histogram)).toBeUndefined();
    });

    it.each(['外部', '缺失', '多条', '非法内容'])('配色%s时仅在读取配色时报错', (mode) => {
        const { wb, line, histogram } = variant((entries, rels) => {
            if (mode === '缺失') delete entries[target];
            if (mode === '非法内容') entries[target] = strToU8('<other/>');
            if (mode === '外部')
                entries[relPath] = strToU8(
                    rels.replace(
                        'Target="colors1.xml"',
                        'Target="https://example.org/colors.xml" TargetMode="External"',
                    ),
                );
            if (mode === '多条')
                entries[relPath] = strToU8(
                    rels.replace(
                        '</Relationships>',
                        `<Relationship Id="extra" Type="${relType.replace('/2011/', '/2012/')}" Target="colors1.xml"/></Relationships>`,
                    ),
                );
        });
        expect(wb.parts.chartColorStyle(line)).toBeUndefined();
        for (let i = 0; i < 2; i++)
            expect(() => wb.parts.chartColorStyle(histogram)).toThrow(
                expect.objectContaining({
                    code: 'INVALID_CHART',
                    path: mode === '外部' || mode === '多条' ? histogram.path : `/${target}`,
                }),
            );
    });

    it('样式与配色各按本工作簿的图表关系查找', () => {
        const { wb, line, histogram } = getCharts();
        expect(wb.parts.chartStyle(line)).toBeUndefined();
        const style = wb.parts.chartStyle(histogram);
        expect(style).toMatchObject({
            path: '/xl/charts/style1.xml',
            id: 366,
            chartArea: { mods: ['allowNoFillOverride', 'allowNoLineOverride'] },
            dataPoint: { fillRef: { idx: 0, styleClr: { val: 'auto' } } },
            dataLabelCallout: { bodyPr: { anchor: 'ctr' }, defRPr: { sz: 900 } },
            dataPointMarkerLayout: { symbol: 'circle', size: 5 },
        });
        expect(wb.parts.chartStyle(histogram)).toBe(style);
        expect(wb.parts.chartColorStyle(histogram)?.id).toBe(10);
        expect(() => wb.parts.chartStyle(getCharts().histogram)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: histogram.path }),
        );
    });
    it('普通图表的 2012 关系和 ChartEx 的 2011 关系可共享同一份样式', () => {
        const { wb, line, histogram } = variant((entries) => {
            entries['xl/charts/_rels/chart1.xml.rels'] = strToU8(
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="style" Type="http://schemas.microsoft.com/office/2012/relationships/chartStyle" Target="style1.xml"/></Relationships>',
            );
        });
        const style = wb.parts.chartStyle(line);
        expect(style?.id).toBe(366);
        expect(wb.parts.chartStyle(histogram)).toBe(style);
    });
    it('同表图表即使配色相同也保留各自的样式', () => {
        const wb = openWorkbook(loadFixture('excel-native/drawing/chartex-series.xlsx'));
        const charts = wb.worksheetAt(0)?.parts.chartExs() ?? [];
        expect(charts.map((chart) => wb.parts.chartStyle(chart)?.id)).toEqual([
            406, 410, 381, 366, 419,
        ]);
    });

    it('样式错误延迟至读取时报告，不影响配色', () => {
        const { wb, histogram } = variant((entries) => {
            Reflect.deleteProperty(entries, 'xl/charts/style1.xml');
        });
        expect(wb.parts.chartColorStyle(histogram)?.id).toBe(10);
        expect(() => wb.parts.chartStyle(histogram)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/xl/charts/style1.xml' }),
        );
    });
});

describe('Excel 绘图三维场景', () => {
    const file = 'excel-native/drawing/scene-rotation.xlsx';
    it('区分形状的相机视角与灯光方向', () => {
        const scenes = openWorkbook(loadFixture(file))
            .worksheets()
            .map((sheet) => {
                const obj = directAnchor(sheet.parts.drawing()?.anchors[0]).object;
                if (obj.type !== 'sp') throw new Error('missing shape');
                return obj.spPr.scene3d;
            });
        expect(scenes).toMatchObject([
            {
                camera: {
                    prst: 'orthographicFront',
                    fov: undefined,
                    zoom: undefined,
                    rot: { lat: 1800000, lon: 20100000, rev: 0 },
                },
                lightRig: { rig: 'threePt', dir: 't', rot: undefined },
            },
            {
                camera: { rot: { lat: 0, lon: 20520000, rev: 20700000 } },
                lightRig: { rot: { lat: 0, lon: 0, rev: 2700000 } },
            },
            {
                camera: {
                    prst: 'legacyPerspectiveFront',
                    fov: 2100000,
                    rot: { lat: 600000, lon: 0, rev: 0 },
                },
            },
        ]);
    });
    it('绘图缺失相机预设时保留错误链', () => {
        const files = unzipSync(loadFixture(file));
        const key = 'xl/drawings/drawing1.xml';
        files[key] = strToU8(
            strFromU8(files[key] ?? new Uint8Array()).replace('prst="orthographicFront"', ''),
        );
        const ws = openWorkbook(zipSync(files)).worksheetAt(0);
        const error = { code: 'INVALID_DRAWING', path: `/${key}` };
        expect(() => ws?.parts.drawing()).toThrowError(
            expect.objectContaining({ ...error, cause: expect.objectContaining(error) }),
        );
    });
    it.each(['br', 'bad'])('图表按需校验场景的照明方向 %s', (dir) => {
        const files = unzipSync(loadFixture(file));
        const key = 'xl/charts/chart1.xml';
        const props = `<c:spPr><a:scene3d><a:camera prst="perspectiveLeft"/><a:lightRig rig="soft" dir="${dir}"/></a:scene3d></c:spPr>`;
        files[key] = strToU8(
            strFromU8(files[key] ?? new Uint8Array()).replace('</c:chart>', `</c:chart>${props}`),
        );
        const ws = openWorkbook(zipSync(files)).worksheetAt(0);
        if (dir === 'br') expect(ws?.parts.charts()[0]?.spPr?.scene3d?.lightRig.dir).toBe('br');
        else
            expect(() => ws?.parts.charts()).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART', path: `/${key}` }),
            );
    });
});

describe('Excel 形状的斜面与材质', () => {
    const file = 'excel-native/drawing/shape-bevels.xlsx';
    it('保留顶底斜面、主题色、负深度与空斜面', () => {
        const shapes = openWorkbook(loadFixture(file))
            .worksheets()
            .map((sheet) => {
                const obj = directAnchor(sheet.parts.drawing()?.anchors[0]).object;
                if (obj.type !== 'sp') throw new Error('missing shape');
                return obj.spPr.sp3d;
            });
        expect(shapes).toMatchObject([
            {
                z: -38100,
                extrusionH: 152400,
                contourW: 31750,
                prstMaterial: 'softmetal',
                bevelT: { w: 63500, h: 38100, prst: 'convex' },
                bevelB: { w: 57150, h: 25400, prst: 'slope' },
                extrusionClr: { type: 'schemeClr', val: 'accent3' },
                contourClr: { type: 'schemeClr', val: 'accent2' },
            },
            {
                prstMaterial: undefined,
                bevelT: { w: undefined, h: undefined, prst: undefined },
                bevelB: undefined,
            },
            { z: 127000, extrusionH: 88900, prstMaterial: 'plastic', bevelT: undefined },
        ]);
    });
    it('轮廓颜色缺失时按需报告绘图路径', () => {
        const files = unzipSync(loadFixture(file));
        const key = 'xl/drawings/drawing1.xml';
        files[key] = strToU8(
            strFromU8(files[key] ?? new Uint8Array()).replace(
                /<a:contourClr>.*?<\/a:contourClr>/s,
                '<a:contourClr/>',
            ),
        );
        const ws = openWorkbook(zipSync(files)).worksheetAt(0);
        const error = { code: 'INVALID_DRAWING', path: `/${key}` };
        expect(() => ws?.parts.drawing()).toThrowError(
            expect.objectContaining({ ...error, cause: expect.objectContaining(error) }),
        );
    });
    it.each(['1', '-1'])('图表背景按需读取斜面高度 %s', (h) => {
        const files = unzipSync(loadFixture(file));
        const key = 'xl/charts/chart1.xml';
        const props = `<c:spPr><a:sp3d><a:bevelT h="${h}"/></a:sp3d></c:spPr>`;
        files[key] = strToU8(
            strFromU8(files[key] ?? new Uint8Array()).replace('</c:chart>', `</c:chart>${props}`),
        );
        const ws = openWorkbook(zipSync(files)).worksheetAt(0);
        if (h === '1') expect(ws?.parts.charts()[0]?.spPr?.sp3d?.bevelT?.h).toBe(1);
        else
            expect(() => ws?.parts.charts()).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART', path: `/${key}` }),
            );
    });
});

it('读取 Excel 重存的滚动条上限 30001', () => {
    const wb = openWorkbook(loadFixture('excel-resaved/worksheet/scroll-maximum.xlsx'));
    const controls = wb.worksheet('Empty')?.parts.formControlProperties();
    expect(controls?.find((c) => c.objectType === 'Scroll')?.max).toBe(30001);
});

it('Excel 在工作表控件列表和每个控件外各写一层 x14 选择分支', () => {
    const x14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const wb = openWorkbook(loadFixture('excel-native/worksheet/form-controls.xlsx'));
    const sheet = wb.worksheet('Empty')?.parts.worksheet;
    const item = (shapeId: number, rId: string, name: string, controlPr: object) => ({
        type: 'alternateContent',
        scope: 'control',
        choices: [
            {
                requires: 'x14',
                requiresNamespaces: [x14],
                controls: [{ type: 'control', shapeId, rId, name, controlPr }],
            },
        ],
        fallback: undefined,
    });
    const namespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    expect(sheet?.controls).toMatchObject([
        {
            type: 'alternateContent',
            scope: 'controls',
            choices: [
                {
                    requires: 'x14',
                    requiresNamespaces: [x14],
                    controls: [
                        item(1025, 'rId3', 'Flag', {
                            print: false,
                            linkedCell: undefined,
                            anchor: {
                                moveWithCells: true,
                                sizeWithCells: undefined,
                                from: { namespace, col: 1, colOff: 88900, row: 2, rowOff: 0 },
                                to: { namespace, col: 2, colOff: 711200, row: 3, rowOff: 50800 },
                            },
                        }),
                        item(1026, 'rId4', 'Second', {
                            locked: false,
                            anchor: { moveWithCells: undefined, sizeWithCells: undefined },
                        }),
                        item(1027, 'rId5', 'Third', { print: undefined }),
                        item(1028, 'rId6', 'Choose', {
                            autoLine: undefined,
                            listFillRange: undefined,
                        }),
                        item(1029, 'rId7', 'Steps', {
                            anchor: { moveWithCells: true, sizeWithCells: true },
                        }),
                    ],
                },
            ],
            fallback: undefined,
        },
    ]);
    expect(wb.worksheet('SingleCell')?.parts.worksheet.controls).toEqual([]);
});

it('按控件声明顺序读取 Excel 表单属性，分别保留选择状态、来源公式与内联项', () => {
    const first = openWorkbook(loadFixture('excel-native/worksheet/form-controls.xlsx')).worksheet(
        'Empty',
    )?.parts;
    if (!first) throw new Error('Missing worksheet Empty');
    expect(first.formControlProperties()).toMatchObject([
        {
            objectType: 'CheckBox',
            checked: 'Checked',
            fmlaLink: '$A$2',
            lockText: true,
            noThreeD: true,
        },
        { objectType: 'CheckBox', checked: 'Mixed' },
        { objectType: 'CheckBox', checked: undefined },
        {
            objectType: 'Drop',
            fmlaRange: '$F$1:$F$3',
            sel: 2,
            dropStyle: 'comboedit',
            itemLst: undefined,
        },
        { objectType: 'Spin', min: 3, max: 70, inc: 2, page: 10, val: 15 },
    ]);
    const second = openWorkbook(
        loadFixture('excel-native/worksheet/form-control-properties.xlsx'),
    ).worksheet('Empty')?.parts;
    if (!second) throw new Error('Missing worksheet Empty');
    const menu = second.formControlProperties('rId10');
    const all = second.formControlProperties();
    expect(all).toMatchObject([
        { objectType: 'List', seltype: 'extended', multiSel: '3', sel: 2, fmlaRange: '$G$1:$G$3' },
        {
            objectType: 'Scroll',
            horiz: true,
            min: 5,
            max: 30000,
            page: 31,
            val: 14,
            fmlaLink: '$A$4',
        },
        { objectType: 'Radio', firstButton: true, fmlaLink: '$A$6', checked: undefined },
        { objectType: 'Radio', checked: 'Checked', firstButton: undefined, fmlaLink: undefined },
        { objectType: 'Label', lockText: true },
        { objectType: 'GBox', noThreeD: true },
        { objectType: 'Button', lockText: true },
        {
            objectType: 'Drop',
            fmlaRange: undefined,
            sel: 2,
            itemLst: {
                items: [{ val: 'Tea & Coffee' }, { val: 'L_x0041_' }, { val: 'Tea & Coffee' }],
            },
        },
    ]);
    expect(menu).toBe(all[7]);
});

it('空 rgb 不阻断标准数据条与 x14 边框颜色的关联', () => {
    const files = unzipSync(loadFixture('excel-native/worksheet/x14-data-bars.xlsx'));
    const key = 'xl/worksheets/sheet1.xml';
    const sheet = files[key];
    if (!sheet) throw new Error('缺少数据条工作表');
    files[key] = strToU8(
        strFromU8(sheet)
            .replace('<color rgb="FF638EC6"/>', '<color rgb=""/>')
            .replace('<x14:borderColor rgb="FF000000"/>', '<x14:borderColor rgb=""/>'),
    );
    const wb = openWorkbook(zipSync(files));
    const blocks = wb.worksheet('Bars')?.conditionalFormattings();
    expect(blocks?.[0]?.rules[0]).toMatchObject({ partModel: { dataBar: { color: { rgb: '' } } } });
    expect(blocks?.[1]?.rules[0]).toMatchObject({
        x14Extension: { dataBar: { borderColor: { rgb: '' } } },
    });
    expect(wb.diagnostics()).toEqual(
        ['color', 'borderColor'].map((element) => ({
            code: 'INVALID_VALUE',
            path: '/xl/worksheets/sheet1.xml',
            element,
            attribute: 'rgb',
            rawValue: '',
            message: `Empty rgb "" on <${element}> in /xl/worksheets/sheet1.xml`,
        })),
    );
});

describe('瀑布图样式条目的子元素位置', () => {
    const target = 'xl/charts/style1.xml';
    const path = `/${target}`;
    const labels =
        /(<cs:dataLabel>.*?<\/cs:dataLabel>)(<cs:dataLabelCallout>.*?<\/cs:dataLabelCallout>)/;
    function waterfall(edit?: (xml: string) => string) {
        const files = unzipSync(loadFixture('excel-native/drawing/chartex-waterfall.xlsx'));
        const bytes = files[target];
        if (!bytes) throw new Error('缺少瀑布图样式');
        if (edit) {
            const xml = strFromU8(bytes);
            const edited = edit(xml);
            expect(edited).not.toBe(xml);
            files[target] = strToU8(edited);
        }
        const wb = openWorkbook(zipSync(files));
        const chart = wb.worksheetAt(0)?.parts.chartExs()[0];
        if (!chart) throw new Error('缺少瀑布图');
        expect(wb.diagnostics()).toStrictEqual([]);
        return { wb, chart };
    }

    it('原生样式没有诊断', () => {
        const { wb, chart } = waterfall();
        expect(wb.parts.chartStyle(chart)?.diagnostics).toStrictEqual([]);
        expect(wb.diagnostics()).toStrictEqual([]);
    });

    it.each([
        {
            parent: 'categoryAxis',
            element: 'spPr',
            code: 'OUT_OF_ORDER_ELEMENT',
            message: 'Out-of-order <cs:spPr> in <cs:categoryAxis>',
            pattern: /(<cs:spPr>.*?<\/cs:spPr>)(<cs:defRPr sz="900"\/>)(?=<\/cs:categoryAxis>)/,
        },
        {
            parent: 'dataLabel',
            element: 'dataLabelCallout',
            code: 'UNEXPECTED_ELEMENT',
            message: 'Unexpected <cs:dataLabelCallout> in <cs:dataLabel>',
            pattern: /(<\/cs:dataLabel>)(<cs:dataLabelCallout>.*?<\/cs:dataLabelCallout>)/,
        },
        {
            parent: 'dataPointMarker',
            element: 'dataPointMarkerLayout',
            code: 'UNEXPECTED_ELEMENT',
            message: 'Unexpected <cs:dataPointMarkerLayout> in <cs:dataPointMarker>',
            pattern: /(<\/cs:dataPointMarker>)(<cs:dataPointMarkerLayout [^>]+\/>)/,
        },
    ] as const)(
        '加载样式后聚合 $parent 内 $element 的诊断',
        ({ parent, element, code, message, pattern }) => {
            const { wb, chart } = waterfall((xml) => xml.replace(pattern, '$2$1'));
            const style = wb.parts.chartStyle(chart);
            if (!style) throw new Error('缺少瀑布图样式');
            const expected = [{ path, code, element, message }];
            expect(style.diagnostics).toStrictEqual(expected);
            expect(style.xmlDocument().root.child(parent)?.children().at(-1)?.name).toBe(element);
            if (element === 'spPr') expect(style.categoryAxis.spPr?.ln?.w).toBe(9525);
            else expect(style[element]).toBeUndefined();
            expect(wb.parts.chartStyle(chart)).toBe(style);
            expect(wb.diagnostics()).toStrictEqual(expected);
        },
    );

    it.each([
        ['顶层 dataLabelCallout 早于 dataLabel', (xml: string) => xml.replace(labels, '$2$1')],
        [
            '分类轴重复 spPr',
            (xml: string) => xml.replace('</cs:categoryAxis>', '<cs:spPr/></cs:categoryAxis>'),
        ],
    ] as const)('%s 时拒绝读取样式', (_, edit) => {
        const { wb, chart } = waterfall(edit);
        expect(() => wb.parts.chartStyle(chart)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path }),
        );
    });
});

describe('Excel 样张中的标准 sqref 简写', () => {
    it.each(['B:B', '3:5'])('保留保护区域和忽略错误的 %s', (raw) => {
        for (const [element, original] of [
            ['protectedRange', 'A1:B4'],
            ['ignoredError', 'A2'],
        ] as const) {
            const files = unzipSync(
                loadFixture('excel-resaved/worksheet/print-breaks-and-ranges.xlsx'),
            );
            const part = 'xl/worksheets/sheet1.xml';
            const xml = files[part];
            if (!xml) throw new Error(part);
            files[part] = strToU8(
                strFromU8(xml).replace(
                    `<${element} sqref="${original}"`,
                    `<${element} sqref="${raw}"`,
                ),
            );
            const ws = openWorkbook(zipSync(files)).worksheetAt(0)?.parts.worksheet;
            expect(ws?.diagnostics).toEqual([]);
            expect(ws?.protectedRanges?.[0]).toMatchObject({
                name: 'EditableArea',
                sqref: element === 'protectedRange' ? raw : 'A1:B4',
            });
            expect(ws?.ignoredErrors?.[0]).toMatchObject({
                numberStoredAsText: true,
                sqref: element === 'ignoredError' ? raw : 'A2',
            });
        }
    });
    it.each([
        ['B:B', 'B1048576', 'B1:B1048576'],
        ['3:5', 'XFD5', 'A3:XFD5'],
    ])('展开标准验证 %s 并保留跨表规则', (raw, addr, ref) => {
        const files = unzipSync(loadFixture('excel-native/worksheet/cross-sheet-validation.xlsx'));
        const part = 'xl/worksheets/sheet2.xml';
        const xml = files[part];
        if (!xml) throw new Error(part);
        files[part] = strToU8(strFromU8(xml).replace('sqref="A2:A4"', `sqref="${raw}"`));
        const ws = openWorkbook(zipSync(files)).worksheet('Entry');
        expect(ws?.parts.worksheet.diagnostics).toEqual([]);
        expect(ws?.cell(addr).dataValidations()[0]).toMatchObject({
            source: 'standard',
            sqref: raw,
            ranges: [{ ref }],
        });
        expect(
            ws?.dataValidations().some((rule) => rule.source === 'x14' && rule.sqref === 'B2:B4'),
        ).toBe(true);
    });
});

it('在原生控件样张的副本中分别保留对象、预览和控件，仅读取对象的关系 ID', () => {
    const files = unzipSync(loadFixture('excel-native/worksheet/form-controls.xlsx'));
    const key = 'xl/worksheets/sheet1.xml';
    const bytes = files[key];
    assert.isDefined(bytes);
    const original = openWorkbook(zipSync(files)).worksheet('Empty')?.parts;
    const marker = '<d:col>1</d:col><d:colOff>0</d:colOff><d:row>1</d:row><d:rowOff>0</d:rowOff>';
    const ole = `<oleObjects xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
        <mc:AlternateContent>
            <mc:Choice Requires="x14">
                <oleObject progId="Package" shapeId="2048" r:id="object">
                    <objectPr r:id="preview" defaultSize="0">
                        <anchor moveWithCells="1"><from>${marker}</from><to>${marker.replace('>1<', '>4<')}</to></anchor>
                    </objectPr>
                </oleObject>
            </mc:Choice>
            <mc:Fallback><oleObject shapeId="2048" r:id="object"/></mc:Fallback>
        </mc:AlternateContent>
    </oleObjects>`;
    files[key] = strToU8(strFromU8(bytes).replace('<controls>', `${ole}<controls>`));
    const parts = openWorkbook(zipSync(files)).worksheet('Empty')?.parts;
    expect(parts?.worksheet.oleObjects).toMatchObject([
        {
            scope: 'oleObjects',
            choices: [
                {
                    requires: 'x14',
                    oleObjects: [
                        {
                            scope: 'oleObject',
                            choices: [
                                {
                                    oleObjects: [
                                        {
                                            rId: 'object',
                                            objectPr: {
                                                rId: 'preview',
                                                anchor: { to: { col: 4 } },
                                            },
                                        },
                                    ],
                                },
                            ],
                            fallback: { oleObjects: [{ rId: 'object', objectPr: undefined }] },
                        },
                    ],
                },
            ],
            fallback: undefined,
        },
    ]);
    expect(original?.worksheet.controls).toHaveLength(1);
    expect(original?.formControlProperties()).toHaveLength(5);
    expect(parts?.worksheet.controls).toEqual(original?.worksheet.controls);
    expect(parts?.formControlProperties().map((p) => p.path)).toEqual(
        original?.formControlProperties().map((p) => p.path),
    );
});

it('原生动态数组阻塞样张同时保留动态数组和富值索引', () => {
    const wb = openWorkbook(loadFixture('excel-native/worksheet/arrays-and-data-tables.xlsx'));
    const sheet = wb.worksheet('Empty');
    const meta = wb.parts.metadata();
    expect(sheet?.parts.worksheet.rows.get(1)?.cells.get(8)).toMatchObject({ cm: 1, vm: 1 });
    expect(meta?.valueMetadata).toEqual([{ rc: [{ t: 2, v: 0 }] }]);
    expect(meta?.futureMetadata).toMatchObject([
        { name: 'XLDAPR', bk: [{ extLst: [{ type: 'dynamicArrayProperties', fDynamic: true }] }] },
        {
            name: 'XLRICHVALUE',
            bk: [
                { extLst: [{ type: 'rvb', uri: '{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}', i: 0 }] },
            ],
        },
    ]);
    expect(sheet?.cell('H1').formula()?.isDynamic).toBe(true);
});

it('富值索引损坏只在显式读取元数据或公式需要元数据时抛错', () => {
    const files = unzipSync(loadFixture('excel-native/worksheet/arrays-and-data-tables.xlsx'));
    const metadata = files['xl/metadata.xml'];
    const sheet = files['xl/worksheets/sheet1.xml'];
    assert.isDefined(metadata);
    assert.isDefined(sheet);
    files['xl/metadata.xml'] = strToU8(
        strFromU8(metadata).replace('<xlrd:rvb i="0"/>', '<xlrd:rvb i="-1"/>'),
    );
    files['xl/worksheets/sheet1.xml'] = strToU8(
        strFromU8(sheet).replace('</row>', '<c r="J1"><f>1+2</f></c></row>'),
    );
    const wb = openWorkbook(zipSync(files));
    const ws = wb.worksheet('Empty');
    expect(ws?.cell('J1').formula()?.text).toBe('1+2');
    expect(ws?.cell('D1').formula()?.isDynamic).toBe(false);
    const error = expect.objectContaining({ code: 'INVALID_METADATA', path: '/xl/metadata.xml' });
    expect(() => ws?.cell('H1').formula()).toThrowError(error);
    expect(() => wb.parts.metadata()).toThrowError(error);
});
