import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, expectTypeOf, it } from 'vitest';

import * as docxSubpath from '../src/docx.js';
import * as formulaSubpath from '../src/formula.js';
import {
    DocxError,
    DrawingMlError,
    FormulaError,
    OpcError,
    PptxError,
    XlsxError,
    XmlError,
    docx,
    formula,
    opc,
    openDocument,
    openPackage,
    openPresentation,
    openWorkbook,
    pptx,
    xlsx,
    xml,
} from '../src/index.js';
import type { OpenPackageOptions, PartDiagnostic, PartDiagnosticCode } from '../src/index.js';
import * as opcSubpath from '../src/opc.js';
import type { FSlideObject } from '../src/pptx.js';
import * as pptxSubpath from '../src/pptx.js';
import { FPresentation, FSlide, openPresentation as openPptxFromSubpath } from '../src/pptx.js';
import type {
    FAlignment,
    FBorder,
    FBorderSide,
    FConditionalFormatting,
    FConditionalFormattingRule,
    FDataValidation,
    FDifferentialStyle,
    FDrawingAnchor,
    FDrawingClientData,
    FDrawingObject,
    FFill,
    FFont,
    FGradientFill,
    FGradientStop,
    FNamedStyle,
    FNumberFormat,
    FProtection,
    FStyleColor,
} from '../src/xlsx.js';
import * as xlsxSubpath from '../src/xlsx.js';
import { FCol, FWorkbook, openWorkbook as openFromSubpath } from '../src/xlsx.js';
import * as xmlSubpath from '../src/xml.js';

const fixturePath = path.resolve(
    path.dirname(fileURLToPath(import.meta.url)),
    '../../xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx',
);

describe('ooxml-inspector aggregate entry', () => {
    it('总入口、docx 命名空间与子路径共享 Word 入口和错误类型', () => {
        expect(openDocument).toBe(docx.openDocument);
        expect(openDocument).toBe(docxSubpath.openDocument);
        expect(docx.FDocument).toBe(docxSubpath.FDocument);
        expect(DocxError).toBe(docx.DocxError);
        expect(DocxError).toBe(docxSubpath.DocxError);
        expect(DrawingMlError).toBe(docx.DrawingMlError);
        expectTypeOf<PartDiagnostic>().toEqualTypeOf<docx.PartDiagnostic>();
        expectTypeOf<PartDiagnosticCode>().toEqualTypeOf<docx.PartDiagnosticCode>();
        expectTypeOf<docx.CommentsPart>().toEqualTypeOf<docxSubpath.CommentsPart>();
        expectTypeOf<docx.CommentsExtendedPart>().toEqualTypeOf<docxSubpath.CommentsExtendedPart>();
        expectTypeOf<docx.CommentsIdsPart>().toEqualTypeOf<docxSubpath.CommentsIdsPart>();
        expectTypeOf<docx.CommentsExtensiblePart>().toEqualTypeOf<docxSubpath.CommentsExtensiblePart>();
        expectTypeOf<docx.PeoplePart>().toEqualTypeOf<docxSubpath.PeoplePart>();
    });

    it('DOCX 形状、文本框与组合类型在命名空间和子路径中一致', () => {
        expectTypeOf<docx.WordprocessingShape>().toEqualTypeOf<docxSubpath.WordprocessingShape>();
        expectTypeOf<docx.WordTextbox>().toEqualTypeOf<docxSubpath.WordTextbox>();
        expectTypeOf<docx.WordLinkedTextbox>().toEqualTypeOf<docxSubpath.WordLinkedTextbox>();
        expectTypeOf<docx.WordprocessingGroup>().toEqualTypeOf<docxSubpath.WordprocessingGroup>();
        expectTypeOf<docx.WordGroupItem>().toEqualTypeOf<docxSubpath.WordGroupItem>();
        expectTypeOf<docx.WordGraphicFrame>().toEqualTypeOf<docxSubpath.WordGraphicFrame>();
    });

    it('DOCX 内容控件与元数据类型在命名空间和子路径中一致', () => {
        expectTypeOf<docx.SdtBlock>().toEqualTypeOf<docxSubpath.SdtBlock>();
        expectTypeOf<docx.SdtRun>().toEqualTypeOf<docxSubpath.SdtRun>();
        expectTypeOf<docx.SdtRow>().toEqualTypeOf<docxSubpath.SdtRow>();
        expectTypeOf<docx.SdtCell>().toEqualTypeOf<docxSubpath.SdtCell>();
        expectTypeOf<docx.SdtProperties>().toEqualTypeOf<docxSubpath.SdtProperties>();
        expectTypeOf<docx.SdtEndProperties>().toEqualTypeOf<docxSubpath.SdtEndProperties>();
        expectTypeOf<docx.SdtControl>().toEqualTypeOf<docxSubpath.SdtControl>();
        expectTypeOf<docx.SdtDataBinding>().toEqualTypeOf<docxSubpath.SdtDataBinding>();
        expectTypeOf<docx.SdtCheckbox>().toEqualTypeOf<docxSubpath.SdtCheckbox>();
        expectTypeOf<docx.SdtCheckboxSymbol>().toEqualTypeOf<docxSubpath.SdtCheckboxSymbol>();
        expectTypeOf<docx.SdtListItem>().toEqualTypeOf<docxSubpath.SdtListItem>();
        expectTypeOf<docx.SdtDate>().toEqualTypeOf<docxSubpath.SdtDate>();
        expectTypeOf<docx.SdtDocPart>().toEqualTypeOf<docxSubpath.SdtDocPart>();
        expectTypeOf<docx.FontEntry>().toEqualTypeOf<docxSubpath.FontEntry>();
        expectTypeOf<docx.FontSignature>().toEqualTypeOf<docxSubpath.FontSignature>();
        expectTypeOf<docx.EmbeddedFont>().toEqualTypeOf<docxSubpath.EmbeddedFont>();
        expectTypeOf<docx.CustomXmlPropertiesPart>().toEqualTypeOf<docxSubpath.CustomXmlPropertiesPart>();
        expectTypeOf<docx.CustomProperty>().toEqualTypeOf<docxSubpath.CustomProperty>();
        expectTypeOf<docx.DocPropVariant>().toEqualTypeOf<docxSubpath.DocPropVariant>();
        expectTypeOf<docx.DocPropArray>().toEqualTypeOf<docxSubpath.DocPropArray>();
        expectTypeOf<docx.DocPropVector>().toEqualTypeOf<docxSubpath.DocPropVector>();
        expectTypeOf<docx.DocPropVstream>().toEqualTypeOf<docxSubpath.DocPropVstream>();
        expectTypeOf<docx.DocPropArrayBaseType>().toEqualTypeOf<docxSubpath.DocPropArrayBaseType>();
        expectTypeOf<docx.DocPropVectorBaseType>().toEqualTypeOf<docxSubpath.DocPropVectorBaseType>();
        expectTypeOf<docx.DocumentParts['fontTable']>().returns.toEqualTypeOf<
            docxSubpath.FontTablePart | undefined
        >();
        expectTypeOf<docx.DocumentParts['appProperties']>().returns.toEqualTypeOf<
            docxSubpath.AppPropertiesPart | undefined
        >();
        expectTypeOf<docx.DocumentParts['customProperties']>().returns.toEqualTypeOf<
            docxSubpath.CustomPropertiesPart | undefined
        >();
        expectTypeOf<docx.DocumentParts['customXml']>().returns.toEqualTypeOf<
            readonly docxSubpath.CustomXmlItemPart[]
        >();
    });

    it('修订的 Part Model 类型可从 docx 命名空间和子路径访问', () => {
        expectTypeOf<docx.TrackChange>().toEqualTypeOf<docxSubpath.TrackChange>();
        expectTypeOf<docx.RunTrackChange>().toEqualTypeOf<docxSubpath.RunTrackChange>();
        expectTypeOf<docx.RunTrackChangeContent>().toEqualTypeOf<docxSubpath.RunTrackChangeContent>();
        expectTypeOf<docx.MoveRangeMarker>().toEqualTypeOf<docxSubpath.MoveRangeMarker>();
        expectTypeOf<docx.ParagraphRunProperties>().toEqualTypeOf<docxSubpath.ParagraphRunProperties>();
        expectTypeOf<docx.CellChange>().toEqualTypeOf<docxSubpath.CellChange>();
    });

    it('脚注和尾注的 Part Model 类型可从 docx 命名空间和子路径访问', () => {
        expectTypeOf<docx.FootnotesPart>().toEqualTypeOf<docxSubpath.FootnotesPart>();
        expectTypeOf<docx.EndnotesPart>().toEqualTypeOf<docxSubpath.EndnotesPart>();
        expectTypeOf<docx.Note>().toEqualTypeOf<docxSubpath.Note>();
        expectTypeOf<docx.NoteType>().toEqualTypeOf<docxSubpath.NoteType>();
        expectTypeOf<docx.NumberFormat>().toEqualTypeOf<docxSubpath.NumberFormat>();
        expectTypeOf<docx.FootnotePosition>().toEqualTypeOf<docxSubpath.FootnotePosition>();
        expectTypeOf<docx.EndnotePosition>().toEqualTypeOf<docxSubpath.EndnotePosition>();
        expectTypeOf<docx.NoteNumberRestart>().toEqualTypeOf<docxSubpath.NoteNumberRestart>();
        expectTypeOf<docx.FootnoteProperties>().toEqualTypeOf<docxSubpath.FootnoteProperties>();
        expectTypeOf<docx.EndnoteProperties>().toEqualTypeOf<docxSubpath.EndnoteProperties>();
        expectTypeOf<docx.DocumentFootnoteProperties>().toEqualTypeOf<docxSubpath.DocumentFootnoteProperties>();
        expectTypeOf<docx.DocumentEndnoteProperties>().toEqualTypeOf<docxSubpath.DocumentEndnoteProperties>();
        expectTypeOf<docx.DocumentParts['footnotes']>().returns.toEqualTypeOf<
            docx.FootnotesPart | undefined
        >();
        expectTypeOf<docx.DocumentParts['endnotes']>().returns.toEqualTypeOf<
            docx.EndnotesPart | undefined
        >();
    });

    it('re-exports xlsx via root entry, xlsx namespace, and ./xlsx subpath', () => {
        const bytes = fs.readFileSync(fixturePath);

        const wb1 = openWorkbook(bytes);
        const wb2 = xlsx.openWorkbook(bytes);
        const wb3 = openFromSubpath(bytes);

        expect(wb1).toBeInstanceOf(FWorkbook);
        expect(wb2).toBeInstanceOf(xlsx.FWorkbook);
        expect(wb3).toBeInstanceOf(FWorkbook);
        expect(wb1.worksheetAt(0)?.cell('A1').value).toBe(42.5);
        expect(wb2.worksheetAt(0)?.cell('D1').value).toBe('Hello');
        expect(wb1.worksheetAt(0)?.row(1)).toBeInstanceOf(xlsx.FRow);
        expect(wb2.worksheetAt(0)?.col('A')).toBeInstanceOf(FCol);
        const f1 = wb3.worksheetAt(0)?.cell('F1');
        expect(f1?.value).toBe('#DIV/0!');
        expect(f1?.valueType).toBe('error');
        expect(wb1.diagnostics()).toEqual([]);
        expectTypeOf<PartDiagnostic>().toEqualTypeOf<xlsx.PartDiagnostic>();
        expectTypeOf<PartDiagnostic>().toEqualTypeOf<pptx.PartDiagnostic>();
        expectTypeOf<PartDiagnosticCode>().toEqualTypeOf<
            | 'OUT_OF_ORDER_ELEMENT'
            | 'UNEXPECTED_ELEMENT'
            | 'CONFLICTING_ELEMENTS'
            | 'MISSING_REQUIRED_ATTRIBUTE'
            | 'INVALID_VALUE'
        >();
        expectTypeOf<PartDiagnostic>().toEqualTypeOf<{
            readonly code: PartDiagnosticCode;
            readonly path: string;
            readonly message: string;
            readonly element?: string;
            readonly attribute?: string;
            readonly rawValue?: string;
        }>();
        expectTypeOf<PartDiagnosticCode>().toEqualTypeOf<xlsx.PartDiagnosticCode>();
        expectTypeOf<PartDiagnosticCode>().toEqualTypeOf<pptx.PartDiagnosticCode>();
        expectTypeOf(wb1.diagnostics()).toEqualTypeOf<readonly PartDiagnostic[]>();
    });

    it('通过聚合入口和 xlsx 子路径读取表格与表格列', () => {
        const bytes = fs.readFileSync(
            path.join(path.dirname(fixturePath), '../tables/comments-and-totals.xlsx'),
        );
        const table = openWorkbook(bytes).table('OrdersTable');
        expectTypeOf(table).toEqualTypeOf<xlsx.FTable | undefined>();
        expect(table).toBeInstanceOf(xlsxSubpath.FTable);
        expect(table?.column('Price')).toBeInstanceOf(xlsxSubpath.FTableColumn);
        expect(xlsx.FTable).toBe(xlsxSubpath.FTable);
        expect(xlsx.FTableColumn).toBe(xlsxSubpath.FTableColumn);
    });

    it('通过聚合入口查询标准与跨表数据验证', () => {
        const bytes = fs.readFileSync(
            path.join(path.dirname(fixturePath), 'cross-sheet-validation.xlsx'),
        );
        const ws = openFromSubpath(bytes).worksheet('Entry');
        if (!ws) throw new Error('缺少 Entry 工作表');
        expectTypeOf<FDataValidation>().toEqualTypeOf<xlsx.FDataValidation>();
        expectTypeOf(ws.dataValidations()).toEqualTypeOf<readonly FDataValidation[]>();
        const hits = ws.cell('B3').dataValidations();
        expectTypeOf(hits).toEqualTypeOf<readonly FDataValidation[]>();
        expect(ws.dataValidations().map((rule) => rule.source)).toEqual(['standard', 'x14', 'x14']);
        expect(hits[0]).toBe(ws.dataValidations()[1]);
        expect(hits[0]?.formula1).toBe("'Source Data'!$A$1:$A$3");
    });

    it('通过聚合入口读取条件格式与差量格式', () => {
        const bytes = fs.readFileSync(
            path.join(path.dirname(fixturePath), '../styles/conditional-table-formats.xlsx'),
        );
        const ws = openFromSubpath(bytes).worksheetAt(0);
        if (!ws) throw new Error('缺少工作表');
        expectTypeOf<FConditionalFormatting>().toEqualTypeOf<xlsx.FConditionalFormatting>();
        expectTypeOf<FConditionalFormattingRule>().toEqualTypeOf<xlsx.FConditionalFormattingRule>();
        expectTypeOf<FDifferentialStyle>().toEqualTypeOf<xlsx.FDifferentialStyle>();
        expectTypeOf(ws.conditionalFormattings()).toEqualTypeOf<
            readonly FConditionalFormatting[]
        >();
        const block = ws.cell('B2').conditionalFormattings()[0];
        expect(block).toBe(ws.conditionalFormattings()[0]);
        expectTypeOf(block?.rules).toEqualTypeOf<
            readonly FConditionalFormattingRule[] | undefined
        >();
        const style = block?.rules[0]?.style();
        expectTypeOf(style).toEqualTypeOf<FDifferentialStyle | undefined>();
        expect(style?.font?.bold).toBe(true);
    });

    it('re-exports pptx via root entry, pptx namespace, and ./pptx subpath', () => {
        const bytes = fs.readFileSync(
            new URL(
                '../../pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx',
                import.meta.url,
            ),
        );

        const p1 = openPresentation(bytes);
        const p2 = pptx.openPresentation(bytes);
        const p3 = openPptxFromSubpath(bytes);

        expect(p1).toBeInstanceOf(FPresentation);
        expect(p2).toBeInstanceOf(pptx.FPresentation);
        expect(p3).toBeInstanceOf(FPresentation);
        expect(p1.slideAt(0)).toBeInstanceOf(pptx.FSlide);
        expect(p2.slideById(257)).toBeInstanceOf(FSlide);
        expect(p3.slides()[0]?.parts.slide.clrMapOvr).toEqual({ type: 'master' });
        expect(p3.slideAt(0)?.parts.charts()).toEqual([]);
        expect(p1.diagnostics()).toEqual([]);
        expectTypeOf(p1.diagnostics()).toEqualTypeOf<readonly PartDiagnostic[]>();
        expectTypeOf(p3.slides()).toEqualTypeOf<readonly pptx.FSlide[]>();
        expectTypeOf<FSlideObject>().toEqualTypeOf<pptx.FSlideObject>();
        expectTypeOf(p3.slides()[0]?.objects()).toEqualTypeOf<
            readonly FSlideObject[] | undefined
        >();
        for (const key of [
            'FShape',
            'FPicture',
            'FConnector',
            'FGroupShape',
            'FGraphicFrame',
            'FContentPart',
            'drawingTextBodyToPlainText',
        ] as const) {
            expect(pptxSubpath[key]).toBeTypeOf('function');
            expect(pptx[key]).toBe(pptxSubpath[key]);
        }
        const shape = p1.slideAt(0)?.shapes()[0];
        expect(shape).toBeInstanceOf(pptxSubpath.FShape);
        if (!shape?.partModel.txBody) expect.fail('缺少标题文本');
        expect(pptx.drawingTextBodyToPlainText(shape.partModel.txBody)).toBe(shape.text());
        expect(p1.slideCount).toBe(2);
        expect(p2.firstSlideNum).toBe(3);
        expect(p3.slideSize).toEqual({ cx: 9144000, cy: 6858000, type: 'screen4x3' });
    });

    it('通过根入口、xlsx 命名空间和子路径查询工作簿样式', () => {
        const bytes = fs.readFileSync(
            new URL(
                '../../xlsx/tests/fixtures/excel-native/styles/named-style-local-overrides.xlsx',
                import.meta.url,
            ),
        );
        const named: xlsx.FNamedStyle | undefined = openWorkbook(bytes).namedStyle('Probe');
        const normal: FNamedStyle | undefined = openFromSubpath(bytes).normalStyle();
        const format: FNumberFormat | undefined = named?.numFmt;
        const base: xlsx.FNumberFormat | undefined = normal?.numFmt;
        expect(format?.formatCode).toBe('0.00');
        expect(base?.id).toBe(0);
        const font: FFont | undefined = named?.font;
        const color = font?.color;
        expectTypeOf(color).toEqualTypeOf<FStyleColor | undefined>();
        expectTypeOf<FStyleColor>().toEqualTypeOf<xlsx.FStyleColor>();
        expectTypeOf(named?.fill).toEqualTypeOf<FFill | undefined>();
        expectTypeOf(named?.border).toEqualTypeOf<FBorder | undefined>();
        expectTypeOf<xlsx.FFill['gradient']>().toEqualTypeOf<FGradientFill | undefined>();
        expectTypeOf<xlsx.FGradientFill['stops']>().toEqualTypeOf<readonly FGradientStop[]>();
        expectTypeOf<xlsx.FBorder['left']>().toEqualTypeOf<FBorderSide | undefined>();
        expect(named?.fill?.fgColor?.rgb).toBe('FFE699');
        expect(named?.border?.left?.hasLine).toBe(false);
        expect(font?.bold).toBe(true);
        expect(color?.partModel.theme).toBe(1);
        expect(color?.rgb).toBe('000000');
        expect(normal?.builtinId).toBe(0);
        expect(xlsx.openWorkbook(bytes).defaultStyle()?.namedStyle?.name).toBe(normal?.name);
    });
});

it('公开入口保留 Excel 原生样张的旋转编码和保护声明', () => {
    const wb = openFromSubpath(
        fs.readFileSync(
            new URL(
                '../../xlsx/tests/fixtures/excel-native/styles/alignment-protection.xlsx',
                import.meta.url,
            ),
        ),
    );
    const ws = wb.worksheetAt(0);
    expectTypeOf<xlsx.FStyle['alignment']>().toEqualTypeOf<FAlignment | undefined>();
    expectTypeOf<xlsx.FDeclaredStyle['protection']>().toEqualTypeOf<FProtection | undefined>();
    expectTypeOf<xlsx.FNamedStyle['alignment']>().toEqualTypeOf<xlsx.FAlignment | undefined>();
    expectTypeOf<xlsx.FNamedStyle['protection']>().toEqualTypeOf<xlsx.FProtection | undefined>();
    const rotations = ['A4', 'A5', 'A6'].map((ref) => ws?.cell(ref).style()?.alignment);
    expect(rotations.map((a) => a?.textRotation)).toEqual([45, 120, 255]);
    expect(rotations[1]?.partModel.textRotation).toBe(120);
    const cell = ws?.cell('A7');
    const protection = cell?.declaredStyle()?.protection;
    expect(protection).toMatchObject({ locked: false, hidden: true });
    expect(protection?.partModel).toBe(cell?.style()?.partModel.protection);
});

it('公开入口重导出 XLSX 绘图对象门面并支持真机样张查询', () => {
    const wb = openFromSubpath(
        fs.readFileSync(
            new URL(
                '../../xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx',
                import.meta.url,
            ),
        ),
    );
    const ws = wb.worksheetAt(0);
    expectTypeOf<FDrawingObject>().toEqualTypeOf<xlsx.FDrawingObject>();
    expectTypeOf<FDrawingAnchor>().toEqualTypeOf<xlsx.FDrawingAnchor>();
    expectTypeOf<FDrawingClientData>().toEqualTypeOf<xlsx.FDrawingClientData>();
    expectTypeOf(ws?.drawingObjects()).toEqualTypeOf<readonly FDrawingObject[] | undefined>();
    for (const key of [
        'FDrawingShape',
        'FDrawingPicture',
        'FDrawingConnector',
        'FDrawingGroupShape',
        'FDrawingGraphicFrame',
        'FDrawingContentPart',
    ] as const) {
        expect(xlsxSubpath[key]).toBeTypeOf('function');
        expect(xlsx[key]).toBe(xlsxSubpath[key]);
    }
    const shape = ws?.shapes()[0];
    expect(shape).toBeInstanceOf(xlsxSubpath.FDrawingShape);
    expect(shape?.text()).toBe('Hello Drawing');
    expect(ws?.pictures()[0]).toBeInstanceOf(xlsxSubpath.FDrawingPicture);
});

describe('ooxml-inspector foundation subpaths and error classes', () => {
    it('re-exports opc via root entry, opc namespace, and ./opc subpath', () => {
        const bytes = fs.readFileSync(fixturePath);

        const pkg1 = openPackage(bytes);
        const pkg2 = opc.openPackage(bytes);
        const pkg3 = opcSubpath.openPackage(bytes);

        expect(pkg1).toBeInstanceOf(opc.Package);
        expect(pkg2).toBeInstanceOf(opcSubpath.Package);
        expect(pkg3.part('/xl/workbook.xml')).toBeInstanceOf(opc.Part);
        expect(OpcError).toBe(opc.OpcError);
        expect(OpcError).toBe(opcSubpath.OpcError);
        expectTypeOf<OpenPackageOptions>().toEqualTypeOf<opc.OpenPackageOptions>();
        expectTypeOf<OpenPackageOptions>().toEqualTypeOf<opcSubpath.OpenPackageOptions>();
        expectTypeOf<PartDiagnostic>().toEqualTypeOf<opc.PartDiagnostic>();
        expectTypeOf<PartDiagnosticCode>().toEqualTypeOf<opcSubpath.PartDiagnosticCode>();
        expectTypeOf(pkg1.diagnostics()).toEqualTypeOf<readonly opcSubpath.PartDiagnostic[]>();
        expectTypeOf<opc.Relationships['diagnostics']>().toEqualTypeOf<readonly PartDiagnostic[]>();

        expect(() => openPackage(new Uint8Array([0, 1, 2, 3]))).toThrow(OpcError);
        expect(() => openWorkbook(new Uint8Array([0, 1, 2, 3]))).toThrow(OpcError);
    });

    it('re-exports xml via root entry, xml namespace, and ./xml subpath', () => {
        const doc1 = xml.XmlDocument.parse('<root a="1">hi</root>');
        const doc2 = xmlSubpath.XmlDocument.parse('<root a="1">hi</root>');

        expect(doc1).toBeInstanceOf(xmlSubpath.XmlDocument);
        expect(doc2.root.attr('a')).toBe('1');
        expect(doc2.root.text()).toBe('hi');
        expect(xml.readXml).toBe(xmlSubpath.readXml);
        expect(xml.readXmlBytes).toBe(xmlSubpath.readXmlBytes);
        expect(XmlError).toBe(xml.XmlError);
        expect(XmlError).toBe(xmlSubpath.XmlError);

        expect(() => xml.XmlDocument.parse('<root>')).toThrow(XmlError);
    });

    it('re-exports formula via root entry, formula namespace, and ./formula subpath', () => {
        expect(formula.parseFormula('SUM(A1:A3)').type).toBe('CallExpr');
        expect(formula.shiftFormula('SUM(A1:A3)', 1, 0)).toBe('SUM(A2:A4)');
        expect(formula.tokenizeFormula).toBe(formulaSubpath.tokenizeFormula);
        expect(formula.parseFormula).toBe(formulaSubpath.parseFormula);
        expect(formula.shiftFormula).toBe(formulaSubpath.shiftFormula);
        expect(FormulaError).toBe(formula.FormulaError);
        expect(FormulaError).toBe(formulaSubpath.FormulaError);

        expect(() => formula.parseFormula('=A1')).toThrow(FormulaError);
    });

    it('re-exports format and shared error classes from root entry with identical references', () => {
        expect(XlsxError).toBe(xlsx.XlsxError);
        expect(XlsxError).toBe(xlsxSubpath.XlsxError);
        expect(PptxError).toBe(pptx.PptxError);
        expect(PptxError).toBe(pptxSubpath.PptxError);
        expect(DrawingMlError).toBe(xlsx.DrawingMlError);
        expect(DrawingMlError).toBe(pptx.DrawingMlError);
    });
});
