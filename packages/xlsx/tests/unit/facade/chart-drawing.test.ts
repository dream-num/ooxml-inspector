import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { expect, it, vi } from 'vitest';
import {
    SPREADSHEET_STRICT_NS as ns,
    OFFICE_REL_STRICT_NS as rel,
} from '../../../src/common/namespace.js';
import { DrawingMlError, openWorkbook } from '../../../src/index.js';

const dml = 'http://purl.oclc.org/ooxml/drawingml';
const chart = `${dml}/chart`;
const target = `<c:userShapes xmlns:c="${chart}" xmlns:d="${dml}/chartDrawing"><d:absSizeAnchor><d:from><d:x>0</d:x><d:y>1</d:y></d:from><d:ext cx="5" cy="10"/><d:pic/></d:absSizeAnchor></c:userShapes>`;
const ref = '<c:userShapes r:id="u"/>';
const link = `<Relationship Id="u" Type="${rel}/chartUserShapes" Target="one.xml"/>`;

function openChartWorkbook({
    relationships = link,
    drawingXml = target,
    userShapesXml = ref,
    overrideXml = `<a:themeOverride xmlns:a="${dml}/main"/>`,
} = {}) {
    const rels = (body: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
        );
    const frame = (id: number) =>
        `<x:absoluteAnchor><x:pos x="0" y="0"/><x:ext cx="4" cy="4"/><x:graphicFrame><x:nvGraphicFramePr><x:cNvPr id="${id}" name="C"/><x:cNvGraphicFramePr/></x:nvGraphicFramePr><x:xfrm/><a:graphic><a:graphicData uri="${chart}"><c:chart r:id="c${id}"/></a:graphicData></a:graphic></x:graphicFrame><x:clientData/></x:absoluteAnchor>`;
    const model = (body: string) =>
        strToU8(
            `<c:chartSpace xmlns:c="${chart}" xmlns:r="${rel}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart>${body}</c:chartSpace>`,
        );
    const wb = openWorkbook(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
            ),
            '_rels/.rels': rels(
                `<Relationship Id="w" Type="${rel}/officeDocument" Target="book.xml"/>`,
            ),
            'book.xml': strToU8(
                `<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="s"/></sheets></workbook>`,
            ),
            '_rels/book.xml.rels': rels(
                `<Relationship Id="s" Type="${rel}/worksheet" Target="s.xml"/>`,
            ),
            's.xml': strToU8(
                `<worksheet xmlns="${ns}" xmlns:r="${rel}"><sheetData/><drawing r:id="d"/></worksheet>`,
            ),
            '_rels/s.xml.rels': rels(`<Relationship Id="d" Type="${rel}/drawing" Target="d.xml"/>`),
            'd.xml': strToU8(
                `<x:wsDr xmlns:x="${dml}/spreadsheetDrawing" xmlns:a="${dml}/main" xmlns:c="${chart}" xmlns:r="${rel}">${frame(1)}${frame(2)}</x:wsDr>`,
            ),
            '_rels/d.xml.rels': rels(
                `<Relationship Id="c1" Type="${rel}/chart" Target="a.xml"/><Relationship Id="c2" Type="${rel}/chart" Target="b.xml"/>`,
            ),
            'a.xml': model(userShapesXml),
            'b.xml': model(ref),
            '_rels/a.xml.rels': rels(relationships),
            '_rels/b.xml.rels': rels(link.replace('one.xml', 'two.xml')),
            'one.xml': strToU8(drawingXml),
            'two.xml': strToU8(target.replace('cx="5"', 'cx="7"')),
            'override.xml': strToU8(overrideXml),
        }),
    );
    const [a, b] = wb.worksheetAt(0)?.parts.charts() ?? [];
    if (!a || !b) throw new Error('Missing test charts');
    return { wb, a, b };
}

it('Strict 图表按来源部件区分同名关系，按目标路径复用', () => {
    const { wb, a, b } = openChartWorkbook();
    const first = wb.parts.chartDrawing(a);
    expect(first?.anchors[0]).toMatchObject({
        type: 'absSizeAnchor',
        ext: { cx: 5 },
        object: { type: 'pic' },
    });
    expect(wb.parts.chartDrawing(b)?.path).toBe('/two.xml');
    expect(wb.parts.chartDrawing(a)).toBe(first);
    const shared = openChartWorkbook({ relationships: link.replace('one.xml', 'two.xml') });
    const drawing = shared.wb.parts.chartDrawing(shared.a);
    expect(drawing?.path).toBe('/two.xml');
    expect(drawing?.anchors[0]).toMatchObject({ ext: { cx: 7 } });
    expect(shared.wb.parts.chartDrawing(shared.b)).toBe(drawing);
});

it('不按孤立关系猜测绘图，先校验图表归属', () => {
    const { wb, a } = openChartWorkbook({ drawingXml: '<bad/>', userShapesXml: '' });
    expect(wb.parts.chartDrawing(a)).toBeUndefined();
    for (const foreign of [openChartWorkbook({ userShapesXml: '' }).a, { ...a }])
        expect(() => wb.parts.chartDrawing(foreign)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/a.xml' }),
        );
});

it.each([
    ['', target, '/a.xml'],
    [link.replace('chartUserShapes', 'drawing'), target, '/a.xml'],
    [
        link.replace(
            'Target="one.xml"',
            'TargetMode="External" Target="https://example.org/d.xml"',
        ),
        target,
        '/a.xml',
    ],
    [link.replace('one.xml', 'lost.xml'), target, '/lost.xml'],
    [link, '<bad/>', '/one.xml'],
])('关系或绘图损坏只在访问对应目标时失败 %#', (rels, xml, path) => {
    const { wb, a, b } = openChartWorkbook({ relationships: rels, drawingXml: xml });
    expect(a.userShapesRId).toBe('u');
    expect(wb.parts.chartStyle(a)).toBeUndefined();
    for (let i = 0; i < 2; i++)
        expect(() => wb.parts.chartDrawing(a)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path }),
        );
    expect(wb.parts.chartDrawing(b)?.path).toBe('/two.xml');
});
it('透出底层 XML 错误', () => {
    const { wb, a } = openChartWorkbook({ drawingXml: '<unbound:bad/>' });
    expect(() => wb.parts.chartDrawing(a)).toThrow(XmlError);
});

const overrideRel = `<Relationship Id="t" Type="${rel}/themeOverride" Target="override.xml"/>`;

it('只认本工作簿已加载的图表，忽略同名后缀的其他关系并缓存缺失结果', () => {
    const { wb, a } = openChartWorkbook({
        relationships: overrideRel.replace(
            rel,
            'http://schemas.microsoft.com/office/2012/relationships',
        ),
    });
    const reads = vi.spyOn(a.rawPart, 'relationships');
    expect(wb.parts.chartThemeOverride(a)).toBeUndefined();
    expect(wb.parts.chartThemeOverride(a)).toBeUndefined();
    expect(reads).toHaveBeenCalledTimes(1);
    for (const foreign of [openChartWorkbook().a, { ...a }]) {
        expect(() => wb.parts.chartThemeOverride(foreign)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: a.path }),
        );
    }
});

it.each([
    [overrideRel + overrideRel.replace('Id="t"', 'Id="t2"'), '/a.xml'],
    [overrideRel.replace('Target=', 'TargetMode="External" Target='), '/a.xml'],
    [overrideRel.replace('override.xml', 'lost.xml'), '/lost.xml'],
    [overrideRel, '/override.xml'],
])('主题覆盖关系或声明损坏时仅在访问时失败，允许重试 %#', (relationships, path) => {
    const { wb, a, b } = openChartWorkbook({ relationships, overrideXml: '<other/>' });
    const reads = vi.spyOn(a.rawPart, 'relationships');
    for (let i = 0; i < 2; i++) {
        expect(() => wb.parts.chartThemeOverride(a)).toThrowError(
            expect.objectContaining({ code: 'INVALID_THEME', path }),
        );
    }
    expect(reads).toHaveBeenCalledTimes(2);
    expect(wb.parts.chartThemeOverride(b)).toBeUndefined();
    expect(wb.parts.chartStyle(a)).toBeUndefined();
    expect(wb.parts.chartColorStyle(a)).toBeUndefined();
});

it('主题覆盖 XML 畸形时保留底层错误，重试成功后缓存解析结果', () => {
    const { wb, a } = openChartWorkbook({ relationships: overrideRel });
    const part = wb.rawPackage.part('/override.xml');
    if (!part) expect.fail('缺少主题覆盖部件');
    const reads = vi.spyOn(part, 'bytes').mockReturnValueOnce(strToU8('<unbound:bad/>'));
    try {
        wb.parts.chartThemeOverride(a);
        expect.fail('应拒绝未绑定的前缀');
    } catch (err) {
        expect(err).toBeInstanceOf(DrawingMlError);
        expect(err).toMatchObject({
            code: 'INVALID_THEME',
            path: part.path,
            cause: expect.any(XmlError),
        });
    }
    const override = wb.parts.chartThemeOverride(a);
    expect(override?.rawPart).toBe(part);
    expect(wb.parts.chartThemeOverride(a)).toBe(override);
    expect(reads).toHaveBeenCalledTimes(2);
});
