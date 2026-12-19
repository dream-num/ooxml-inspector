import { FormulaError } from '@ooxml-inspector/formula';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OFFICE_REL_NS, SPREADSHEET_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { openWorkbook } from '../../../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XDA_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';

function buildWorkbookBytes(sheetRows: string, metadataXml?: string): Uint8Array {
    const hasMeta = metadataXml !== undefined;
    const files: Record<string, Uint8Array> = {
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        '_rels/.rels': strToU8(
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        ),
        'xl/workbook.xml': strToU8(
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        ),
        'xl/_rels/workbook.xml.rels': strToU8(
            `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>${
                hasMeta
                    ? `<Relationship Id="rId2" Type="${OFFICE_REL_NS}/sheetMetadata" Target="metadata.xml"/>`
                    : ''
            }</Relationships>`,
        ),
        'xl/worksheets/sheet1.xml': strToU8(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData>${sheetRows}</sheetData></worksheet>`,
        ),
    };
    if (metadataXml !== undefined) {
        files['xl/metadata.xml'] = strToU8(metadataXml);
    }
    return zipSync(files);
}

function openSheet1(sheetRows: string, metadataXml?: string) {
    const wb = openWorkbook(buildWorkbookBytes(sheetRows, metadataXml));
    const ws = wb.worksheet('Sheet1');
    if (ws === undefined) {
        throw new Error('Sheet1 missing in test workbook');
    }
    return ws;
}

function expectXlsxError(fn: () => unknown, code: string, cellRef?: string): XlsxError {
    try {
        fn();
        expect.unreachable(`expected XlsxError(${code})`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        const xlsxErr = err as XlsxError;
        expect(xlsxErr.code).toBe(code);
        if (cellRef !== undefined) {
            expect(xlsxErr.cellRef).toBe(cellRef);
        }
        return xlsxErr;
    }
}

describe('facade/formula (FCell.formula() and FFormula)', () => {
    it('普通、共享和数组公式仅在生效正文中去掉前导等号', () => {
        const wb = openWorkbook(
            buildWorkbookBytes(`
            <row r="1">
                <c r="B1"><f>=C1*2</f></c>
                <c r="D1"><f t="shared" ref="D1:D2" si="0">=C1*2</f></c>
                <c r="E1"><f t="array" ref="E1:E2">=C1:C2*2</f></c>
            </row>
            <row r="2"><c r="D2"><f t="shared" si="0"/></c></row>`),
        );
        const ws = wb.worksheetAt(0);
        if (!ws) {
            throw new Error('Sheet1 missing in test workbook');
        }
        expect(ws.cell('D2').formula()).toMatchObject({
            text: 'C2*2',
            partModel: { text: undefined },
            masterPartModel: { text: '=C1*2' },
        });
        for (const ref of ['B1', 'D1', 'E1', 'E2']) {
            const cell = ws.cell(ref);
            const text = ref.startsWith('E') ? 'C1:C2*2' : 'C1*2';
            const formula = cell.formula();
            expect(formula?.text).toBe(text);
            expect(formula?.masterPartModel.text).toBe(`=${text}`);
            expect(formula?.partModel).toBe(cell.partModel?.f);
            expect(cell.partModel?.f?.text).toBe(ref === 'E2' ? undefined : `=${text}`);
        }
        expect(wb.diagnostics()).toStrictEqual(
            ['=C1*2', '=C1*2', '=C1:C2*2'].map((rawValue) => ({
                code: 'INVALID_VALUE',
                path: '/xl/worksheets/sheet1.xml',
                message: expect.any(String),
                element: 'f',
                rawValue,
            })),
        );
    });

    it.each([
        [' =C1*2', 'C1*2'],
        ['=', '='],
        ['==C1*2', '==C1*2'],
        [' C1=2', ' C1=2'],
    ])('保留公式原文 %s 并区分前导符与比较符', (raw, text) => {
        const wb = openWorkbook(buildWorkbookBytes(`<row r="1"><c r="D1"><f>${raw}</f></c></row>`));
        expect(wb.worksheetAt(0)?.cell('D1').formula()).toMatchObject({
            text,
            partModel: { text: raw },
        });
        expect(wb.diagnostics().map((d) => d.rawValue)).toEqual(raw === ' C1=2' ? [] : [raw]);
    });

    it('resolves normal formulas, empty <f/>, and ST_Xstring decoded text', () => {
        const ws = openSheet1(
            '<row r="1">' +
                '<c r="A1"><v>10</v></c>' +
                '<c r="B1"><f>A1+1</f><v>11</v></c>' +
                '<c r="C1"><f t="normal">"A_x0041__x000A_B"</f></c>' +
                '<c r="D1"><f/></c>' +
                '</row>',
        );

        expect(ws.cell('A1').formula()).toBeUndefined();
        expect(ws.cell('Z9').formula()).toBeUndefined();

        const b1 = ws.cell('B1').formula();
        expect(b1).toMatchObject({
            type: 'normal',
            text: 'A1+1',
            range: undefined,
            isMaster: true,
            masterRef: 'B1',
            si: undefined,
            isDynamic: false,
            partModel: { t: undefined, text: 'A1+1' },
            masterPartModel: { t: undefined, text: 'A1+1' },
        });
        expect(b1?.partModel).toBe(b1?.masterPartModel);

        expect(ws.cell('C1').formula()).toMatchObject({
            type: 'normal',
            text: '"AA\nB"',
            isMaster: true,
            masterRef: 'C1',
        });
        expect(ws.cell('D1').formula()).toMatchObject({
            type: 'normal',
            text: undefined,
            isMaster: true,
            masterRef: 'D1',
        });
    });

    it('expands shared formulas (si) with 2D shifts, modulo wrap-around, holes, overrides, and slave text override', () => {
        const ws = openSheet1(
            '<row r="1">' +
                '<c r="A1"><f t="shared" ref="A1:A2" si="0">A1048576</f></c>' +
                '<c r="B1"><f t="shared" ref="B1:B2" si="1">SUM(A1048575:A1048576)</f></c>' +
                '<c r="C1"><f t="shared" ref="C1:D1" si="2">XFD1</f></c>' +
                '<c r="D1"><f t="shared" si="2"/></c>' +
                '</row>' +
                '<row r="2">' +
                '<c r="A2"><f t="shared" si="0"/></c>' +
                '<c r="B2"><f t="shared" si="1"/></c>' +
                '<c r="E2"><f t="shared" ref="E2:F3" si="3">A1+$A1+A$1+$A$1</f></c>' +
                '<c r="F2"><f t="shared" si="3"/></c>' +
                '<c r="G2"><f t="shared" ref="G2:G4" si="4">A1*10</f></c>' +
                '<c r="H2"><f t="shared" ref="H2:H4" si="5">A1*10</f></c>' +
                '<c r="I2"><f t="shared" ref="I2:I3" si="6">A1*10</f></c>' +
                // 主格在 ref 右上角，从属格在左下角（负列偏移越界回绕）
                '<c r="K2"><f t="shared" ref="J2:K3" si="7">A1+1</f></c>' +
                '</row>' +
                '<row r="3">' +
                '<c r="E3"><f t="shared" si="3"/></c>' +
                '<c r="F3"><f t="shared" si="3"/></c>' +
                '<c r="G3"><v>999</v></c>' +
                '<c r="H3"><f>123+4</f></c>' +
                '<c r="I3"><f t="shared" si="6">99999</f></c>' +
                '<c r="J3"><f t="shared" si="7"/></c>' +
                '<c r="K3"><f t="shared" si="7"/></c>' +
                '</row>' +
                '<row r="4">' +
                '<c r="G4"><f t="shared" si="4"/></c>' +
                '<c r="H4"><f t="shared" si="5"/></c>' +
                '</row>',
        );

        // 越界回绕对齐 Excel XML 共享公式加载行为
        expect(ws.cell('A2').formula()).toMatchObject({
            type: 'shared',
            text: 'A1',
            isMaster: false,
            masterRef: 'A1',
            si: 0,
            isDynamic: false,
        });
        expect(ws.cell('A2').formula()?.range?.ref).toBe('A1:A2');
        expect(ws.cell('B2').formula()?.text).toBe('SUM(A1048576:A1)');
        expect(ws.cell('D1').formula()?.text).toBe('A1');

        // 2D 混合绝对/相对引用偏移
        expect(ws.cell('E2').formula()).toMatchObject({
            type: 'shared',
            text: 'A1+$A1+A$1+$A$1',
            isMaster: true,
            masterRef: 'E2',
            si: 3,
        });
        expect(ws.cell('F2').formula()?.text).toBe('B1+$A1+B$1+$A$1');
        expect(ws.cell('E3').formula()?.text).toBe('A2+$A2+A$1+$A$1');
        expect(ws.cell('F3').formula()?.text).toBe('B2+$A2+B$1+$A$1');

        // ref 内的纯值洞与普通公式覆盖不继承共享公式，前后其余从属格继续共享
        expect(ws.cell('G3').formula()).toBeUndefined();
        expect(ws.cell('G4').formula()?.text).toBe('A3*10');
        expect(ws.cell('H3').formula()).toMatchObject({
            type: 'normal',
            text: '123+4',
            isMaster: true,
            masterRef: 'H3',
        });
        expect(ws.cell('H4').formula()?.text).toBe('A3*10');

        // 从属格误带正文时按 ECMA-376 §18.3.1.40 忽略从属格正文，由主格展开覆盖，同时保留原始 partModel
        const i3 = ws.cell('I3').formula();
        expect(i3).toMatchObject({
            type: 'shared',
            text: 'A2*10',
            isMaster: false,
            masterRef: 'I2',
            si: 6,
            partModel: { t: 'shared', si: 6, text: '99999' },
            masterPartModel: { t: 'shared', ref: 'I2:I3', si: 6, text: 'A1*10' },
        });

        // 主格非左上角，负列偏移越界回绕到 XFD
        expect(ws.cell('J3').formula()).toMatchObject({
            type: 'shared',
            text: 'XFD2+1',
            isMaster: false,
            masterRef: 'K2',
            si: 7,
        });
        expect(ws.cell('K3').formula()?.text).toBe('A2+1');
        // J2 在 ref="J2:K3" 内但缺失 <c>，共享公式按格 opt-in 不继承
        expect(ws.cell('J2').formula()).toBeUndefined();
    });

    it('isolates broken shared formula groups and wraps FormulaError as INVALID_FORMULA', () => {
        const ws = openSheet1(
            '<row r="1">' +
                // 正常普通公式与正常共享组 si=0
                '<c r="A1"><f>1+2</f></c>' +
                '<c r="B1"><f t="shared" ref="B1:B2" si="0">A1*2</f></c>' +
                // 缺失 si
                '<c r="C1"><f t="shared" ref="C1:C2">A1*2</f></c>' +
                // 孤儿 si=9
                '<c r="D1"><f t="shared" si="9"/></c>' +
                // 主格省略 ref
                '<c r="E1"><f t="shared" si="1">A1*2</f></c>' +
                // 主格缺少正文
                '<c r="F1"><f t="shared" ref="F1:F2" si="2"/></c>' +
                // 重复 si=3 主格
                '<c r="G1"><f t="shared" ref="G1:G2" si="3">A1*2</f></c>' +
                '<c r="H1"><f t="shared" ref="H1:H2" si="3">A1*3</f></c>' +
                // 从属格在主格之前（I1 先于 I2）
                '<c r="I1"><f t="shared" si="4"/></c>' +
                // 主格不在自身 ref 内
                '<c r="J1"><f t="shared" ref="J2:J3" si="5">A1*2</f></c>' +
                // 主格公式非法语法（从属格展开时触发 FormulaError 包装）
                '<c r="K1"><f t="shared" ref="K1:K2" si="6">A1+</f></c>' +
                '</row>' +
                '<row r="2">' +
                '<c r="B2"><f t="shared" si="0"/></c>' +
                '<c r="E2"><f t="shared" si="1"/></c>' +
                '<c r="F2"><f t="shared" si="2"/></c>' +
                '<c r="G2"><f t="shared" si="3"/></c>' +
                '<c r="I2"><f t="shared" ref="I1:I3" si="4">A2*2</f></c>' +
                // 主格 J1 不在自身 ref="J2:J3" 内的合法从属格 J2（访问 J2 也必须抛 INVALID_FORMULA）
                '<c r="J2"><f t="shared" si="5"/></c>' +
                '<c r="K2"><f t="shared" si="6"/></c>' +
                '</row>' +
                '<row r="3">' +
                // 从属格落在主格 B1:B2 之外
                '<c r="B3"><f t="shared" si="0"/></c>' +
                '</row>',
        );

        // 同表健康公式不受损坏组影响
        expect(ws.cell('A1').formula()?.text).toBe('1+2');
        expect(ws.cell('B1').formula()?.text).toBe('A1*2');
        expect(ws.cell('B2').formula()?.text).toBe('A2*2');

        // 各类非法共享公式均在访问对应单元格时抛出 INVALID_FORMULA
        expectXlsxError(() => ws.cell('C1').formula(), 'INVALID_FORMULA', 'C1');
        expectXlsxError(() => ws.cell('D1').formula(), 'INVALID_FORMULA', 'D1');
        expectXlsxError(() => ws.cell('E1').formula(), 'INVALID_FORMULA', 'E1');
        expectXlsxError(() => ws.cell('E2').formula(), 'INVALID_FORMULA', 'E2');
        expectXlsxError(() => ws.cell('F1').formula(), 'INVALID_FORMULA', 'F1');
        expectXlsxError(() => ws.cell('F2').formula(), 'INVALID_FORMULA', 'F2');
        expectXlsxError(() => ws.cell('G1').formula(), 'INVALID_FORMULA', 'G1');
        expectXlsxError(() => ws.cell('G2').formula(), 'INVALID_FORMULA', 'G2');
        expectXlsxError(() => ws.cell('H1').formula(), 'INVALID_FORMULA', 'H1');
        expectXlsxError(() => ws.cell('I1').formula(), 'INVALID_FORMULA', 'I1');
        expectXlsxError(() => ws.cell('J1').formula(), 'INVALID_FORMULA', 'J1');
        expectXlsxError(() => ws.cell('J2').formula(), 'INVALID_FORMULA', 'J2');
        expectXlsxError(() => ws.cell('B3').formula(), 'INVALID_FORMULA', 'B3');

        // 非法公式语法经 shiftFormula 抛出的 FormulaError 被包装进 XlsxError.cause
        const syntaxErr = expectXlsxError(() => ws.cell('K2').formula(), 'INVALID_FORMULA', 'K2');
        expect(syntaxErr.cause).toBeInstanceOf(FormulaError);
    });

    const metaXml = `<metadata xmlns="${SPREADSHEET_NS}" xmlns:xda="${XDA_NS}"><metadataTypes count="2"><metadataType name="CUSTOMMETA" minSupportedVersion="120000" cellMeta="1"/><metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/></metadataTypes><futureMetadata name="CUSTOMMETA" count="1"><bk/></futureMetadata><futureMetadata name="XLDAPR" count="2"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="0" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="3"><bk><rc t="1" v="0"/></bk><bk><rc t="2" v="0"/></bk><bk><rc t="2" v="1"/></bk></cellMetadata></metadata>`;

    it('动态数组、传统数组和模拟运算表从属格保留自身的空公式声明', () => {
        const ws = openSheet1(
            '<row r="1">' +
                '<c r="C1" cm="2"><f t="array" ref="C1:C3">OFFSET(A1,0,0,3,1)</f></c>' +
                '<c r="D1"><f t="array" ref="D1:D3">OFFSET(A1,0,0,3,1)</f></c>' +
                '<c r="E1"><f t="dataTable" ref="E1:E3" r1="A1"/></c></row>' +
                '<row r="2"><c r="C2"><f ca="1"/></c><c r="D2"><f ca="1"/></c><c r="E2"><f ca="1"/></c></row>' +
                '<row r="3"><c r="C3"><v>3</v></c><c r="D3"><f/></c></row>',
            metaXml,
        );
        for (const col of ['C', 'D', 'E']) {
            const cell = ws.cell(`${col}2`);
            const f = cell.formula();
            expect(f).toMatchObject({
                type: col === 'E' ? 'dataTable' : 'array',
                text: col === 'E' ? undefined : 'OFFSET(A1,0,0,3,1)',
                range: { ref: `${col}1:${col}3` },
                isMaster: false,
                masterRef: `${col}1`,
                isDynamic: col === 'C',
                si: undefined,
                partModel: {
                    ca: true,
                    t: undefined,
                    text: undefined,
                    ref: undefined,
                    si: undefined,
                },
            });
            expect(f?.partModel).toBe(cell.partModel?.f);
            expect(f?.masterPartModel).toBe(ws.cell(`${col}1`).partModel?.f);
        }
        expect(ws.cell('C3').formula()).toMatchObject({ masterRef: 'C1', partModel: undefined });
        expect(ws.cell('D3').formula()).toMatchObject({
            masterRef: 'D1',
            partModel: { ca: undefined },
        });
    });

    it('区域外的空公式和区域内带正文、类型、ref 或 si 的普通公式保持独立', () => {
        const ws = openSheet1(
            '<row r="1"><c r="A1"><f t="array" ref="A1:E1">A2:E2</f></c>' +
                '<c r="B1"><f>42</f></c><c r="C1"><f t="normal"/></c>' +
                '<c r="D1"><f ref="D1"/></c><c r="E1"><f si="0"/></c>' +
                '<c r="F1"><f ca="1"/></c></row>',
        );
        for (const ref of ['B1', 'C1', 'D1', 'E1', 'F1']) {
            expect(ws.cell(ref).formula()).toMatchObject({
                type: 'normal',
                isMaster: true,
                masterRef: ref,
                text: ref === 'B1' ? '42' : undefined,
            });
        }
        expect(ws.cell('F1').formula()?.partModel?.ca).toBe(true);
    });

    it('resolves array, dynamic array (with metadata dereferencing), and dataTable formulas including missing cells', () => {
        const ws = openSheet1(
            '<row r="1">' +
                // 普通 CSE 数组（省略中间 D2 的 <c>）
                '<c r="D1"><f t="array" ref="D1:D3">A1:A3+1</f><v>11</v></c>' +
                // cm="0" 按默认值视为无元数据
                '<c r="E1" cm="0"><f t="array" ref="E1">SUM(A1:A3)</f></c>' +
                // cm="1" 指向非 XLDAPR -> isDynamic = false
                '<c r="F1" cm="1"><f t="array" ref="F1:F2">A1:A2*2</f></c>' +
                // cm="2" 指向 XLDAPR 且 fDynamic="1" -> isDynamic = true
                '<c r="G1" cm="2"><f t="array" ref="G1:G3">_xlfn.SEQUENCE(3,1)</f><v>1</v></c>' +
                // cm="3" 指向 XLDAPR 但 fDynamic="0" -> isDynamic = false
                '<c r="H1" cm="3"><f t="array" ref="H1:H2">_xlfn.SEQUENCE(2,1)</f></c>' +
                // 2D dataTable（省略部分非首格）
                '<c r="J1"><f t="dataTable" ref="J1:K2" dt2D="1" dtr="1" r1="A1" r2="A2"/><v>41</v></c>' +
                '</row>' +
                '<row r="2">' +
                '<c r="G2"><v>2</v></c>' +
                '</row>' +
                '<row r="3">' +
                '<c r="D3"><v>31</v></c>' +
                '<c r="G3"><v>3</v></c>' +
                '</row>',
            metaXml,
        );

        // 缺失格 D2 仍能反查到 D1:D3 的 CSE 数组公式，且不污染 usedRange
        const d2 = ws.cell('D2');
        expect(d2.exists).toBe(false);
        expect(d2.formula()).toMatchObject({
            type: 'array',
            text: 'A1:A3+1',
            isMaster: false,
            masterRef: 'D1',
            si: undefined,
            isDynamic: false,
            partModel: undefined,
            masterPartModel: { t: 'array', ref: 'D1:D3', text: 'A1:A3+1' },
        });
        expect(d2.formula()?.range?.ref).toBe('D1:D3');

        expect(ws.cell('E1').formula()).toMatchObject({
            type: 'array',
            isMaster: true,
            isDynamic: false,
        });
        expect(ws.cell('F1').formula()?.isDynamic).toBe(false);
        expect(ws.cell('F2').formula()?.isDynamic).toBe(false);

        expect(ws.cell('G1').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.SEQUENCE(3,1)',
            isMaster: true,
            masterRef: 'G1',
            isDynamic: true,
        });
        expect(ws.cell('G2').formula()).toMatchObject({
            type: 'array',
            text: '_xlfn.SEQUENCE(3,1)',
            isMaster: false,
            masterRef: 'G1',
            isDynamic: true,
            partModel: undefined,
        });
        expect(ws.cell('H1').formula()?.isDynamic).toBe(false);

        // dataTable 首格与缺失非首格 K2
        expect(ws.cell('J1').formula()).toMatchObject({
            type: 'dataTable',
            text: undefined,
            isMaster: true,
            masterRef: 'J1',
            isDynamic: false,
            partModel: { t: 'dataTable', ref: 'J1:K2', dt2D: true, dtr: true, r1: 'A1', r2: 'A2' },
        });
        const k2 = ws.cell('K2');
        expect(k2.exists).toBe(false);
        expect(k2.formula()).toMatchObject({
            type: 'dataTable',
            text: undefined,
            isMaster: false,
            masterRef: 'J1',
            isDynamic: false,
            partModel: undefined,
            masterPartModel: {
                t: 'dataTable',
                ref: 'J1:K2',
                dt2D: true,
                dtr: true,
                r1: 'A1',
                r2: 'A2',
            },
        });
        expect(k2.formula()?.range?.ref).toBe('J1:K2');
        expect(ws.usedRange()?.ref).toBe('D1:J3');
    });

    it('throws INVALID_METADATA when array cell cm is dangling or out of bounds', () => {
        const ws1 = openSheet1(
            '<row r="1">' +
                '<c r="A1"><f>1+1</f></c>' +
                '<c r="C1" cm="1"><f t="array" ref="C1:C2">_xlfn.SEQUENCE(2,1)</f></c>' +
                '</row>',
        );
        expect(ws1.cell('A1').formula()?.text).toBe('1+1');
        expectXlsxError(() => ws1.cell('C1').formula(), 'INVALID_METADATA', 'C1');
        expectXlsxError(() => ws1.cell('C2').formula(), 'INVALID_METADATA', 'C1');

        const oobMetaXml = `<metadata xmlns="${SPREADSHEET_NS}" xmlns:xda="${XDA_NS}"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1"/></ext></extLst></bk></futureMetadata><cellMetadata count="5"><bk><rc t="9" v="0"/></bk><bk><rc t="1" v="5"/></bk><bk><rc t="1" v="0"/><rc t="9" v="0"/></bk><bk><rc t="9" v="0"/><rc t="1" v="0"/></bk><bk><rc t="1" v="0"/><rc t="1" v="5"/></bk></cellMetadata></metadata>`;
        const ws2 = openSheet1(
            '<row r="1">' +
                '<c r="A1" cm="99"><f t="array" ref="A1">1</f></c>' +
                '<c r="B1" cm="1"><f t="array" ref="B1">1</f></c>' +
                '<c r="C1" cm="2"><f t="array" ref="C1">1</f></c>' +
                '<c r="D1" cm="3"><f t="array" ref="D1">1</f></c>' +
                '<c r="E1" cm="4"><f t="array" ref="E1">1</f></c>' +
                '<c r="F1" cm="5"><f t="array" ref="F1">1</f></c>' +
                '</row>',
            oobMetaXml,
        );
        expectXlsxError(() => ws2.cell('A1').formula(), 'INVALID_METADATA', 'A1');
        expectXlsxError(() => ws2.cell('B1').formula(), 'INVALID_METADATA', 'B1');
        expectXlsxError(() => ws2.cell('C1').formula(), 'INVALID_METADATA', 'C1');
        // 同一 <bk> 中合法 XLDAPR 之后或之前的非法 rc.t / rc.v 均不得被提前退出跳过
        expectXlsxError(() => ws2.cell('D1').formula(), 'INVALID_METADATA', 'D1');
        expectXlsxError(() => ws2.cell('E1').formula(), 'INVALID_METADATA', 'E1');
        expectXlsxError(() => ws2.cell('F1').formula(), 'INVALID_METADATA', 'F1');
    });
});
