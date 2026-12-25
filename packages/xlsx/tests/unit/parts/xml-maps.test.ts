import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const schema =
    '<Schema ID="s" SchemaLanguage="  application/xml  " Namespace=""><t:root><t:child/></t:root></Schema>';
const map = (binding = '', id = '1') =>
    `<Map ID="${id}" Name="_x0041_" SchemaID="missing" RootElement="root" ShowImportExportValidationErrors="false" AutoFit="1" Append="0" PreserveSortAFLayout="true" PreserveFormat="false">${binding}</Map>`;
const binding =
    '<DataBinding DataBindingName="source" FileBinding="1" ConnectionID="+42" FileBindingName="" DataBindingLoadMode="5"><t:custom/></DataBinding>';
const props = '<xmlPr mapId="0" xpath="/p:item/@a_x0020_b" xmlDataType="string"/>';
const cell = (body = `<xmlCellPr id="1">${props}</xmlCellPr>`, id = '1') =>
    `<singleXmlCell id="${id}" connectionId="0" r="a1">${body}</singleXmlCell>`;
const ext = (uri: string) => `<extLst><ext uri="${uri}"><t:item/></ext></extLst>`;
const mapsError = 'INVALID_XML_MAPS';
const cellsError = 'INVALID_SINGLE_XML_CELLS';
function parts(maps = schema + map(), cells = cell(), strict = false, change = (s: string) => s) {
    const x = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const root = `xmlns="${x}" xmlns:t="urn:arbitrary" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"`;
    const edge = (id: string, type: string, target: string) =>
        `<Relationship Id="${id}" Type="${rel}/${type}" Target="${target}"/>`;
    const edges = (data: string) =>
        strToU8(
            change(
                `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${data}</Relationships>`,
            ),
        );
    const wb = openWorkbook(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
            ),
            '_rels/.rels': edges(edge('w', 'officeDocument', 'w.xml')),
            'w.xml': strToU8(
                `<workbook xmlns="${x}" xmlns:r="${rel}"><sheets><sheet name="A" sheetId="1" r:id="s"/></sheets></workbook>`,
            ),
            '_rels/w.xml.rels': edges(
                edge('s', 'worksheet', 's.xml') + edge('m', 'xmlMaps', 'm.xml'),
            ),
            's.xml': strToU8(`<worksheet xmlns="${x}"><sheetData/></worksheet>`),
            '_rels/s.xml.rels': edges(edge('c', 'tableSingleCells', 'c.xml')),
            'm.xml': strToU8(change(`<MapInfo ${root} SelectionNamespaces="">${maps}</MapInfo>`)),
            'c.xml': strToU8(change(`<singleXmlCells ${root}>${cells}</singleXmlCells>`)),
        }),
    );
    const sheet = wb.worksheetAt(0);
    if (!sheet) throw new Error('缺少测试用工作表');
    return { maps: wb.parts.xmlMaps, cells: sheet.parts.singleXmlCells };
}

it.each([false, true])('读取两份独立的映射声明并区分编码，Strict=%s', (strict) => {
    const alt = '<m:AlternateContent><m:Fallback/></m:AlternateContent>';
    const body = `<xmlCellPr id="2" uniqueName="_x0041_">${props.replace('/>', `>${ext('a')}</xmlPr>`)}${ext('b')}</xmlCellPr>${alt}${ext('c')}`;
    const { maps, cells } = parts(
        `${schema}<Schema ID="b" SchemaRef=""/> ${map(binding)}${map('', '0')}${alt}`,
        cell(body) + cell(undefined, '4294967295'),
        strict,
    );
    const p = maps();
    expect(maps()).toBe(p);
    expect(p).toMatchObject({
        SelectionNamespaces: '',
        schemas: [
            { ID: 's', SchemaLanguage: 'application/xml', Namespace: '', SchemaRef: undefined },
            { ID: 'b', SchemaRef: '', Namespace: undefined, SchemaLanguage: undefined },
        ],
    });
    expect(p?.maps[0]).toEqual({
        ID: 1,
        Name: '_x0041_',
        SchemaID: 'missing',
        RootElement: 'root',
        ShowImportExportValidationErrors: false,
        AutoFit: true,
        Append: false,
        PreserveSortAFLayout: true,
        PreserveFormat: false,
        DataBinding: {
            DataBindingName: 'source',
            FileBinding: true,
            ConnectionID: 42,
            FileBindingName: '',
            DataBindingLoadMode: 5,
        },
    });
    expect(p?.maps[1]).toMatchObject({ ID: 0, DataBinding: undefined });
    expect(p?.xmlDocument()).toBe(p?.xmlDocument());
    const xml = p?.xmlDocument().root.rawStr();
    expect(xml).toContain('<t:child/>');
    expect(xml).toContain('<t:custom/>');
    const target = cells();
    expect(cells()).toBe(target);
    expect(target?.xmlDocument().root.rawStr()).toContain(alt);
    expect(target?.singleXmlCells).toMatchObject([
        {
            id: 1,
            r: 'a1',
            connectionId: 0,
            xmlCellPr: {
                id: 2,
                uniqueName: 'A',
                xmlPr: {
                    mapId: 0,
                    xpath: '/p:item/@a b',
                    xmlDataType: 'string',
                    extLst: [{ uri: 'a' }],
                },
                extLst: [{ uri: 'b' }],
            },
            extLst: [{ uri: 'c' }],
        },
        { id: 4294967295, xmlCellPr: { uniqueName: undefined }, extLst: [] },
    ]);
    expect(target?.singleXmlCells[0]?.extLst[0]?.node.rawStr()).toContain('<t:item/>');
});
it.each([true, false])('保留文件绑定标记和独立连接属性，Strict=%s', (strict) => {
    const body =
        schema +
        map(binding.replace('ConnectionID="+42"', '')) +
        map('<DataBinding DataBindingLoadMode="1" FileBindingName="x"/>', '2') +
        map('<DataBinding DataBindingLoadMode="1" FileBinding="0" ConnectionID="42"/>', '3');
    const part = parts(body, cell(), strict).maps();
    expect(part?.maps.map((m) => m.DataBinding)).toMatchObject([
        { FileBinding: true, ConnectionID: undefined, FileBindingName: '' },
        { FileBinding: undefined, FileBindingName: 'x' },
        { FileBinding: false, ConnectionID: 42 },
    ]);
    expect(part?.diagnostics).toEqual([]);
});
it('保留省略的开关、显式 false 与不在正文列表的基础类型值', () => {
    const b = '<DataBinding DataBindingLoadMode="0"/>';
    const { maps, cells } = parts(
        schema +
            map(b) +
            map(b.replace('DataBindingLoadMode', 'FileBinding="0" DataBindingLoadMode'), '2'),
        cell().replace('xmlDataType="string"', 'xmlDataType="other"'),
    );
    expect(maps()?.maps.map((m) => m.DataBinding?.FileBinding)).toEqual([undefined, false]);
    expect(cells()?.singleXmlCells[0]?.xmlCellPr.xmlPr.xmlDataType).toBe('other');
});
it('重复映射编号按文档顺序保留，不选择引用目标', () => {
    const { maps } = parts(schema + map() + map('', '01').replace('_x0041_', 'B'));
    expect(maps()?.maps.map((m) => [m.ID, m.Name])).toEqual([
        [1, '_x0041_'],
        [1, 'B'],
    ]);
});

it('两份孤立目标不会按路径加载', () => {
    const { maps, cells } = parts(undefined, undefined, false, (s) =>
        s.replace(/\/(xmlMaps|tableSingleCells)"/, '/other"'),
    );
    expect(maps()).toBeUndefined();
    expect(cells()).toBeUndefined();
});
it.each(['duplicate', 'external', 'missing'])('独立报告隐式关系错误 %s', (kind) => {
    for (const target of ['m', 'c']) {
        const { maps, cells } = parts(undefined, undefined, false, (s) =>
            s.replace(/<Relationship Id="[mc]"[^>]*\/>/g, (edge) => {
                if (!edge.includes(`Id="${target}"`)) return edge;
                if (kind === 'duplicate')
                    return edge + edge.replace(`Id="${target}"`, 'Id="second"');
                if (kind === 'external')
                    return edge.replace('Target=', 'TargetMode="External" Target=');
                return edge.replace(`${target}.xml`, 'missing.xml');
            }),
        );
        const broken = target === 'm' ? maps : cells;
        expect(target === 'm' ? cells() : maps()).toBeDefined();
        const errors: unknown[] = [];
        for (let i = 0; i < 2; i++)
            try {
                broken();
            } catch (error) {
                errors.push(error);
            }
        expect(errors).toHaveLength(2);
        expect(errors[0]).not.toBe(errors[1]);
        expect(errors[0]).toMatchObject({ code: target === 'm' ? mapsError : cellsError });
    }
});
it.each([
    '',
    schema,
    map(),
    schema + map() + schema,
    schema + schema + map(),
    schema + map().replace(' ID=', ' id='),
    schema + map().replace('AutoFit="1"', 'AutoFit="yes"'),
    schema + map().replace('Append="0"', 'Append="&#160;0"'),
    schema + map('', '4294967296'),
    schema + map(binding + binding),
    schema +
        map(binding) +
        map(binding.replace('FileBindingName=""', 'FileBindingName="other"'), '2'),
    schema + map(binding) + map(binding, '2'),
    schema + map(binding) + map(binding.replace('source', 'other'), '2'),
    schema + map('<DataBinding/>'),
    schema + map('<DataBinding DataBindingLoadMode="-1"/>'),
    schema + map(binding.replace('<t:custom/>', '<t:a/><t:b/>')),
    schema.replace('</Schema>', '<t:second/></Schema>') + map(),
    schema + map('<bad/>'),
    `${schema + map()}<Map xmlns="${SPREADSHEET_STRICT_NS}"/>`,
])('工作簿映射结构和属性错误不影响单格解析 %#', (body) => {
    const { maps, cells } = parts(body);
    expect(cells()?.singleXmlCells).toHaveLength(1);
    expect(maps).toThrowError(expect.objectContaining({ code: mapsError, path: '/m.xml' }));
});
it.each([
    '',
    cell(''),
    cell() + cell(),
    cell('<xmlCellPr id="1"/>'),
    cell('<xmlCellPr/>'),
    cell().replace('connectionId="0"', ''),
    cell().replace('id="1"', 'id="-1"'),
    cell().replace('mapId="0"', 'mapId="1.2"'),
    cell().replace('xpath=', 'path='),
    cell().replace('xmlDataType=', 'type='),
    cell().replace('xmlPr ', `xmlPr xmlns="${SPREADSHEET_STRICT_NS}" `),
    cell().replace(props, props + props),
    cell().replace(props, ext('a') + props),
    cell().replace(props, props + ext('a') + ext('b')),
    cell().replace(props, props.replace('/>', '><bad/></xmlPr>')),
    cell().replace('</singleXmlCell>', '<bad/></singleXmlCell>'),
])('单格 XML 层次损坏不影响工作簿映射 %#', (body) => {
    const { maps, cells } = parts(undefined, body);
    expect(maps()?.maps).toHaveLength(1);
    expect(cells).toThrowError(expect.objectContaining({ code: cellsError, path: '/c.xml' }));
});
it('按 A1 单格语法校验引用', () => {
    const { cells } = parts(undefined, cell().replace('a1', 'A1:B2'));
    expect(cells).toThrowError(
        expect.objectContaining({ code: 'INVALID_CELL_REF', cellRef: 'A1:B2' }),
    );
});
it.each(['MapInfo', 'singleXmlCells', 'SelectionNamespaces'])(
    '根名称和必填属性按大小写区分 %s',
    (key) => {
        const { maps, cells } = parts(undefined, undefined, false, (s) =>
            s.replaceAll(key, key.toLowerCase()),
        );
        expect(key === 'singleXmlCells' ? cells : maps).toThrowError(
            expect.objectContaining({ code: key === 'singleXmlCells' ? cellsError : mapsError }),
        );
    },
);
