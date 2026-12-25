import {
    DRAWINGML_DIAGRAM_NS,
    DRAWINGML_DIAGRAM_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
} from '@ooxml-inspector/drawingml';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { expect, it, vi } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
} from '../../../src/common/namespace.js';
import { DrawingMlError, XlsxError, openWorkbook } from '../../../src/index.js';
import { XDR_NS, XDR_STRICT_NS } from '../../../src/parts/drawing/index.js';
import { directAnchor } from '../../drawing-anchor.js';

const dsp = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const cacheType = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';
const path = '/xl/drawings/drawing1.xml';
const methods = [
    ['diagramData', 'dm', 'diagramData', 'data'],
    ['diagramLayouts', 'lo', 'diagramLayout', 'layout'],
    ['diagramColors', 'cs', 'diagramColors', 'colors'],
    ['diagramQuickStyles', 'qs', 'diagramQuickStyle', 'quickStyle'],
    ['diagramDrawings', 'cache', 'diagramDrawing', 'drawing'],
] as const;

function ids(n: number) {
    return `<dgm:relIds r:dm="dm${n}" r:lo="lo${n}" r:qs="qs${n}" r:cs="cs${n}"/>`;
}
function frame(payload: string) {
    return `<x:graphicFrame><x:nvGraphicFramePr><x:cNvPr id="1" name="图示"/><x:cNvGraphicFramePr/></x:nvGraphicFramePr>
        <x:xfrm/><a:graphic><a:graphicData uri="${DRAWINGML_DIAGRAM_NS}">${payload}</a:graphicData></a:graphic></x:graphicFrame>`;
}
function anchor(object: string) {
    return `<x:absoluteAnchor><x:pos x="0" y="0"/><x:ext cx="1" cy="1"/>${object}<x:clientData/></x:absoluteAnchor>`;
}
function drawing(anchors: string, strict = false) {
    return strToU8(`<x:wsDr xmlns:x="${strict ? XDR_STRICT_NS : XDR_NS}"
        xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}"
        xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}"
        xmlns:dgm="${strict ? DRAWINGML_DIAGRAM_STRICT_NS : DRAWINGML_DIAGRAM_NS}"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">${anchors}</x:wsDr>`);
}
function rel(id: string, type: string, target: string, external = false) {
    return `<Relationship Id="${id}" Type="${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
}
function rels(body: string) {
    return strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
    );
}
function diagramRels(n: number, omit?: string) {
    const ns = n === 1 ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS;
    return methods
        .filter(([, key]) => key !== omit)
        .map(([, key, kind, file]) => {
            const type = key === 'cache' ? cacheType : `${ns}/${kind}`;
            const name = n === 3 ? `${file}1.XML` : `${file}${n}.xml`;
            return rel(key + n, type, `../diagrams/${name}`);
        })
        .join('');
}
function dataXml(n: number, caches: number[] = [n]) {
    const extensions = caches
        .map(
            (id) => `<a:ext uri="${dsp}"><dsp:dataModelExt relId="cache${id}" minVer="v"/></a:ext>`,
        )
        .join('');
    const point = n === 1 ? '<pt modelId="0"><prSet><extLst/></prSet></pt>' : '';
    return strToU8(
        `<dataModel xmlns="${DRAWINGML_DIAGRAM_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:dsp="${dsp}"><ptLst>${point}</ptLst>${extensions ? `<extLst><a:ext uri="unknown"/>${extensions}</extLst>` : ''}</dataModel>`,
    );
}
function diagrams(n: number) {
    return {
        [`xl/diagrams/data${n}.xml`]: dataXml(n),
        [`xl/diagrams/layout${n}.xml`]: strToU8(
            `<layoutDef xmlns="${DRAWINGML_DIAGRAM_NS}"><layoutNode/></layoutDef>`,
        ),
        [`xl/diagrams/colors${n}.xml`]: strToU8(`<colorsDef xmlns="${DRAWINGML_DIAGRAM_NS}"/>`),
        [`xl/diagrams/quickStyle${n}.xml`]: strToU8(
            `<styleDef xmlns="${DRAWINGML_DIAGRAM_NS}"><styleLbl name="node"/></styleDef>`,
        ),
        [`xl/diagrams/drawing${n}.xml`]: strToU8(
            `<drawing xmlns="${dsp}"><spTree><nvGrpSpPr><cNvPr id="0" name=""/><cNvGrpSpPr/></nvGrpSpPr><grpSpPr/></spTree></drawing>`,
        ),
    };
}

function book(
    anchors: string,
    {
        strict = false,
        relationships = diagramRels(1) + diagramRels(2) + diagramRels(3),
        noDrawing = false,
    } = {},
) {
    const ns = `xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"`;
    const sheetRels = rels(
        rel('d', `${OFFICE_REL_NS}/drawing`, 'drawings/drawing1.xml') +
            rel('hf', `${OFFICE_REL_NS}/drawing`, 'drawings/hf.xml'),
    );
    const wb = openWorkbook(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
            ),
            '_rels/.rels': rels(rel('w', `${OFFICE_REL_NS}/officeDocument`, 'xl/book.xml')),
            'xl/book.xml': strToU8(
                `<workbook ${ns}><sheets><sheet name="S" sheetId="1" r:id="s"/><sheet name="C" sheetId="2" r:id="c"/></sheets></workbook>`,
            ),
            'xl/_rels/book.xml.rels': rels(
                rel('s', `${OFFICE_REL_NS}/worksheet`, 's.xml') +
                    rel('c', `${OFFICE_REL_NS}/chartsheet`, 'c.xml'),
            ),
            'xl/s.xml': strToU8(
                `<worksheet ${ns}><sheetData/>${noDrawing ? '' : '<drawing r:id="d"/>'}<drawingHF r:id="hf"/></worksheet>`,
            ),
            'xl/c.xml': strToU8(
                `<chartsheet ${ns}><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="d"/><drawingHF r:id="hf"/></chartsheet>`,
            ),
            'xl/_rels/s.xml.rels': sheetRels,
            'xl/_rels/c.xml.rels': sheetRels,
            'xl/drawings/drawing1.xml': drawing(anchors, strict),
            'xl/drawings/_rels/drawing1.xml.rels': rels(relationships),
            'xl/drawings/hf.xml': drawing(anchor(frame(ids(9)))),
            ...diagrams(1),
            ...diagrams(2),
        }),
    );
    const ws = wb.worksheetAt(0)?.parts;
    const cs = wb.chartsheetAt(0)?.parts;
    if (!ws || !cs) expect.fail('缺少测试页签');
    return { wb, ws, cs };
}

it.each([false, true])('只保留匹配宿主的直接声明、重复项和显式空串（Strict=%s）', (strict) => {
    const other = strict ? DRAWINGML_DIAGRAM_NS : DRAWINGML_DIAGRAM_STRICT_NS;
    const payload = `${ids(1)}<relIds xmlns="${other}"/><wrapper><dgm:relIds/></wrapper>
        <dgm:relIds r:dm="" r:lo="" r:qs="" r:cs=""/>${ids(1)}`;
    const { ws, wb } = book(anchor(frame(payload)), { strict, relationships: '' });
    const obj = directAnchor(ws.drawing()?.anchors[0]).object;
    if (obj.type !== 'graphicFrame') expect.fail('缺少图示框');
    const full = { dm: 'dm1', lo: 'lo1', qs: 'qs1', cs: 'cs1' };
    expect(obj.graphic.diagramRelIds).toStrictEqual([
        full,
        { dm: '', lo: '', qs: '', cs: '' },
        full,
    ]);
    expect(wb.diagnostics()).toEqual([]);
});

it.each(['lo', 'qs', 'cs'])('单缺 r:%s 时保留省略，绘图诊断只汇总一次', (attribute) => {
    const { wb, ws, cs } = book(anchor(frame(ids(1).replace(`r:${attribute}=`, `${attribute}=`))));
    expect(wb.diagnostics()).toEqual([]);
    const part = cs.drawing();
    const obj = directAnchor(part.anchors[0]).object;
    if (obj.type !== 'graphicFrame') expect.fail('缺少图示框');
    expect(obj.graphic.diagramRelIds).toStrictEqual([
        { dm: 'dm1', lo: 'lo1', qs: 'qs1', cs: 'cs1', [attribute]: undefined },
    ]);
    expect(part.diagnostics).toMatchObject([
        { code: 'MISSING_REQUIRED_ATTRIBUTE', path, element: 'relIds', attribute },
    ]);
    expect(part.diagnostics[0]).not.toHaveProperty('rawValue');
    expect(ws.drawing()).toBe(part);
    expect(wb.diagnostics()).toEqual(part.diagnostics);
});

it.each([
    ids(1).replace('r:dm', 'dm'),
    `<dgm:relIds xmlns:r="${OFFICE_REL_NS}" r:dm="x"/>`,
    ids(1).replace('/>', '><dgm:pt/></dgm:relIds>'),
])('拒绝缺少宿主数据关系属性或图示子元素非法的声明 %#', (payload) => {
    const { ws } = book(anchor(frame(payload)), { strict: true });
    expect(ws.drawing).toThrow(XlsxError);
    expect(ws.drawing).toThrowError(expect.objectContaining({ code: 'INVALID_DRAWING', path }));
});

it('工作表无主绘图或页签没有图示时缓存空数组，忽略页眉页脚', () => {
    const { ws, cs } = book(anchor(frame('')), { noDrawing: true });
    expect(ws.drawing()).toBeUndefined();
    for (const parts of [ws, cs]) {
        expect(parts.drawingHF()?.anchors).toHaveLength(1);
        for (const [method] of methods) {
            const result = parts[method]();
            expect(result).toEqual([]);
            expect(parts[method]()).toBe(result);
        }
    }
});

it.each([false, true])(
    '两种页签按锚点、组合与全部兼容分支顺序读取五类图示，按路径共享（Strict=%s）',
    (strict) => {
        const group = `<x:grpSp><x:nvGrpSpPr><x:cNvPr id="2" name="组"/><x:cNvGrpSpPr/></x:nvGrpSpPr><x:grpSpPr/>
        <mc:AlternateContent><mc:Choice Requires="x">${frame(ids(2))}</mc:Choice><mc:Fallback>${frame(ids(3))}</mc:Fallback></mc:AlternateContent></x:grpSp>`;
        const anchors = `${anchor(frame(ids(1) + ids(1)))}<mc:AlternateContent>
        <mc:Choice Requires="x">${anchor(group)}</mc:Choice>
        <mc:Choice Requires="a">${anchor(frame(ids(2)))}</mc:Choice>
        <mc:Fallback>${anchor(frame(ids(1)))}</mc:Fallback></mc:AlternateContent>`;
        const { wb, ws, cs } = book(anchors, { strict });
        expect(wb.diagnostics()).toEqual([]);
        for (const [method, , , file] of methods) {
            const first = ws[method]();
            const second = cs[method]();
            const paths = [1, 1, 2, 1, 2, 1].map((n) => `/xl/diagrams/${file}${n}.xml`);
            expect(first.map((p) => p.path)).toEqual(paths);
            expect(second.map((p) => p.path)).toEqual(paths);
            expect(first[0]).toBe(first[1]);
            expect(first[0]).toBe(first[3]);
            expect(second[0]).toBe(first[0]);
            expect(second).not.toBe(first);
            expect(ws[method]()).toBe(first);
            expect(cs[method]()).toBe(second);
        }
        expect(wb.diagnostics()).toMatchObject([
            { path: '/xl/diagrams/data1.xml', code: 'UNEXPECTED_ELEMENT', element: 'extLst' },
        ]);
    },
);

it('逐项跳过缺失的布局、配色与快速样式，独立加载时不查询数据关系', () => {
    const { wb, ws, cs } = book(anchor(frame(`<dgm:relIds r:dm="missing"/>${ids(2)}`)));
    for (const parts of [ws, cs]) {
        expect(parts.diagramLayouts()).toHaveLength(1);
        expect(parts.diagramColors()).toHaveLength(1);
        expect(parts.diagramQuickStyles()).toHaveLength(1);
        expect(parts.diagramData).toThrow(DrawingMlError);
    }
    expect(wb.diagnostics().map((d) => d.attribute)).toEqual(['lo', 'qs', 'cs']);
});

it('按数据扩展顺序在主绘图关系表解析缓存，跳过未知扩展和没有扩展的数据', () => {
    const { wb, cs } = book(anchor(frame(ids(1) + ids(2))));
    for (const n of [1, 2]) {
        const part = wb.rawPackage.part(`/xl/diagrams/data${n}.xml`);
        if (!part) expect.fail('缺少图示数据');
        vi.spyOn(part, 'bytes').mockReturnValueOnce(dataXml(n, n === 1 ? [2, 1, 2] : []));
    }
    expect(cs.diagramDrawings().map((p) => p.path)).toEqual(
        [2, 1, 2].map((n) => `/xl/diagrams/drawing${n}.xml`),
    );
});

it.each(methods)(
    '%s 仅在访问时拒绝缺失、错型、外部或悬空关系，可重试',
    (method, key, kind, file) => {
        const type = key === 'cache' ? cacheType : `${OFFICE_REL_NS}/${kind}`;
        const id = `${key}2`;
        const target = `../diagrams/${file}2.xml`;
        for (const [bad, expectedPath] of [
            ['', path],
            [
                rel(id, `${OFFICE_REL_NS}/${key === 'cache' ? 'diagramDrawing' : 'chart'}`, target),
                path,
            ],
            [rel(id, type, 'https://example.org/part', true), path],
            [rel(id, type, '../missing.xml'), '/xl/missing.xml'],
        ] as const) {
            const { ws, cs } = book(anchor(frame(ids(1) + ids(2))), {
                relationships: diagramRels(1) + diagramRels(2, key) + bad,
            });
            const reads = vi.spyOn(cs.drawing().rawPart, 'relationship');
            for (const parts of [ws, cs]) {
                if (method === 'diagramDrawings') expect(parts.diagramData()).toHaveLength(2);
                expect(parts[method]).toThrow(DrawingMlError);
                expect(parts[method]).toThrowError(
                    expect.objectContaining({ code: 'INVALID_DRAWING', path: expectedPath }),
                );
            }
            expect(reads.mock.calls.filter(([name]) => name === id)).toHaveLength(4);
        }
    },
);

it.each(methods)(
    '%s 区分非法声明与畸形 XML，重试成功后缓存整个数组',
    (method, _key, _kind, file) => {
        const { wb, ws } = book(anchor(frame(ids(1) + ids(2))));
        const target = wb.rawPackage.part(`/xl/diagrams/${file}2.xml`);
        if (!target) expect.fail('缺少图示目标');
        const reads = vi
            .spyOn(target, 'bytes')
            .mockReturnValueOnce(strToU8('<bad/>'))
            .mockReturnValueOnce(strToU8('<unbound:bad/>'));
        try {
            ws[method]();
            expect.fail('应拒绝非法根元素');
        } catch (err) {
            expect(err).toBeInstanceOf(DrawingMlError);
            expect(err).toMatchObject({ code: 'INVALID_DRAWING', path: target.path });
        }
        expect(ws[method]).toThrow(XmlError);
        const result = ws[method]();
        expect(result).toHaveLength(2);
        expect(ws[method]()).toBe(result);
        expect(reads).toHaveBeenCalledTimes(3);
    },
);
