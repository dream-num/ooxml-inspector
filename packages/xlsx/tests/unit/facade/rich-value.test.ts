import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
} from '../../../src/common/namespace.js';
import { FRichValue, openWorkbook } from '../../../src/index.js';

const rd = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
const base = 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue';
const relType = 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel';
const imageKey = '_rvRel:LocalImageIdentifier';
const imageType = `${OFFICE_REL_NS}/image`;
const rel = (id: string, type: string, target: string, mode = '') =>
    `<Relationship Id="${id}" Type="${type}" Target="${target}" ${mode}/>`;
const rels = (body: string) =>
    strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
    );
const rvb = (i: number) =>
    `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><rd:rvb i="${i}"/></ext></extLst></bk>`;
const metadata = (records = '<rc t="2" v="0"/>', blocks = rvb(0)) =>
    `<metadata xmlns="${SPREADSHEET_NS}" xmlns:rd="${rd}">
        <metadataTypes><metadataType name="OTHER" minSupportedVersion="1"/><metadataType name="XLRICHVALUE" minSupportedVersion="1"/></metadataTypes>
        ${blocks && `<futureMetadata name="XLRICHVALUE">${blocks}</futureMetadata>`}
        <valueMetadata><bk>${records}</bk></valueMetadata>
    </metadata>`;
const localImage = (key = imageKey, type = 't="i"') =>
    `<s t="_localImage"><k n="${key}" ${type}/></s>`;
const value = (text: string) => `<rv s="0"><v>${text}</v></rv>`;

interface Options {
    cells?: string;
    meta?: string;
    values?: string;
    structures?: string;
    imageRel?: string;
    omitLink?: string;
    omitPart?: string;
}

function book(options: Options = {}) {
    const links = [
        ['sheet.xml', `${OFFICE_REL_NS}/worksheet`],
        ['meta.xml', `${OFFICE_REL_NS}/sheetMetadata`],
        ['data.xml', base],
        ['structure.xml', `${base}Structure`],
        ['images.xml', relType],
    ] as const;
    const files: Record<string, Uint8Array> = {
        '[Content_Types].xml': strToU8(
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>',
        ),
        '_rels/.rels': rels(rel('root', `${OFFICE_REL_NS}/officeDocument`, 'workbook.xml')),
        'workbook.xml': strToU8(
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Sheet" sheetId="1" r:id="sheet.xml"/></sheets></workbook>`,
        ),
        '_rels/workbook.xml.rels': rels(
            links
                .filter(([file]) => file !== options.omitLink)
                .map(([file, type]) => rel(file, type, file))
                .join(''),
        ),
        'sheet.xml': strToU8(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1">${options.cells ?? '<c r="A1" vm="1"/>'}</row></sheetData></worksheet>`,
        ),
        'meta.xml': strToU8(options.meta ?? metadata()),
        'data.xml': strToU8(
            `<rvData xmlns="${rd}" count="1">${options.values ?? value('0')}</rvData>`,
        ),
        'structure.xml': strToU8(
            `<rvStructures xmlns="${rd}" count="1">${options.structures ?? localImage()}</rvStructures>`,
        ),
        'images.xml': strToU8(
            `<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${OFFICE_REL_NS}"><rel r:id="pic"/></richValueRels>`,
        ),
        '_rels/images.xml.rels': rels(options.imageRel ?? rel('pic', imageType, 'test.png')),
        'test.png': new Uint8Array([137, 80, 78, 71]),
    };
    if (options.omitPart) delete files[options.omitPart];
    const wb = openWorkbook(zipSync(files));
    const ws = wb.worksheetAt(0);
    if (!ws) throw new Error('缺少测试工作表');
    return { wb, ws, cell: ws.cell('A1') };
}

describe('单元格富值', () => {
    it('缺失格、未声明 vm 和 vm 为零均不加载元数据，单元格不直接暴露图片入口', () => {
        const { wb, ws, cell } = book({ cells: '<c r="A1"/><c r="B1" vm="0"/>' });
        const load = vi.spyOn(wb.parts, 'metadata');
        expect(cell).not.toHaveProperty('imagePart');
        for (const ref of ['A1', 'B1', 'C1']) expect(ws.cell(ref).richValue()).toBeUndefined();
        expect(load).not.toHaveBeenCalled();
    });

    it('只检查其他类型记录的 t，不解引用 v 或加载富值', () => {
        const { wb, cell } = book({ meta: metadata('<rc t="1" v="99"/>') });
        const load = vi.spyOn(wb.parts, 'richValueData');
        expect(cell.richValue()).toBeUndefined();
        expect(load).not.toHaveBeenCalled();
    });

    it('按各级实际索引配对，跨不同 vm 复用同一条富值，保留原始声明和字符串', () => {
        const { wb, ws, cell } = book({
            cells: '<c r="A1" vm="1"/><c r="B1" vm="2"/>',
            meta: metadata('<rc t="1" v="99"/><rc t="2" v="1"/>', rvb(99) + rvb(0)).replace(
                '</valueMetadata>',
                '<bk><rc t="2" v="1"/></bk></valueMetadata>',
            ),
            values: '<rv s="1"><fb>42</fb><v>008</v><v>_x0041_ </v></rv>',
            structures: `${localImage()}<s t="Custom"><k n="Price"/><k n="Label" t="s"/></s>`,
        });
        const images = vi.spyOn(wb.parts, 'richValueRels');
        const types = vi.spyOn(wb.parts, 'richValueTypes');
        const rv = cell.richValue();
        expect(rv).toBeInstanceOf(FRichValue);
        expect(rv?.index).toBe(0);
        expect(rv?.typeName).toBe('Custom');
        expect(rv?.fallback).toEqual({ type: 'n', value: '42' });
        expect(rv?.properties).toEqual([
            { name: 'Price', keyType: 'd', rawValue: '008' },
            { name: 'Label', keyType: 's', rawValue: 'A ' },
        ]);
        expect(rv?.property('pRiCe')).toBe(rv?.properties[0]);
        expect(rv?.property('Other')).toBeUndefined();
        expect(rv?.partModel).toBe(wb.parts.richValueData()?.rv[0]);
        expect(rv?.partModel.fb?.t).toBeUndefined();
        expect(rv?.structurePartModel).toBe(wb.parts.richValueStructure()?.s[1]);
        expect(rv?.structurePartModel.k[0]?.t).toBeUndefined();
        expect(ws.cell('B1').richValue()).toBe(rv);
        expect(rv?.imagePart()).toBeUndefined();
        expect(images).not.toHaveBeenCalled();
        expect(types).not.toHaveBeenCalled();
    });

    it('显式字符串回退不占键位，结构名区分大小写', () => {
        const { cell } = book({
            values: '<rv s="0"><fb t="s">42</fb><v>0</v></rv>',
            structures: localImage().replace('_localImage', '_localimage'),
        });
        const rv = cell.richValue();
        expect(rv?.fallback).toEqual({ type: 's', value: '42' });
        expect(rv?.imagePart()).toBeUndefined();
    });

    it.each([
        ['缺少元数据关系', { omitLink: 'meta.xml' }, '/sheet.xml'],
        ['元数据关系悬空', { omitPart: 'meta.xml' }, '/meta.xml'],
        ['vm 越界', { cells: '<c r="A1" vm="2"/>' }, '/meta.xml'],
        ['类型越界', { meta: metadata('<rc t="3" v="0"/>') }, '/meta.xml'],
        [
            '命中后仍有非法类型',
            { meta: metadata('<rc t="2" v="0"/><rc t="3" v="0"/>') },
            '/meta.xml',
        ],
        ['缺少同名未来元数据', { meta: metadata(undefined, '') }, '/meta.xml'],
        ['未来元数据块越界', { meta: metadata('<rc t="2" v="1"/>') }, '/meta.xml'],
        ['缺少块级 rvb', { meta: metadata(undefined, '<bk/>') }, '/meta.xml'],
    ] as const)('%s 时报告元数据错误', (_, options, path) => {
        const { cell } = book(options);
        expect(() => cell.richValue()).toThrowError(
            expect.objectContaining({ code: 'INVALID_METADATA', path }),
        );
    });

    it.each([
        ['缺少数据关系', { omitLink: 'data.xml' }, '/meta.xml'],
        ['数据关系悬空', { omitPart: 'data.xml' }, '/data.xml'],
        ['富值索引越界', { meta: metadata(undefined, rvb(1)) }, '/data.xml'],
        ['缺少结构关系', { omitLink: 'structure.xml' }, '/data.xml'],
        ['结构关系悬空', { omitPart: 'structure.xml' }, '/structure.xml'],
        ['结构索引越界', { values: '<rv s="1"><v>0</v></rv>' }, '/structure.xml'],
        ['值少于键', { structures: '<s t="test"><k n="a"/><k n="b"/></s>' }, '/data.xml'],
        ['值多于键', { values: '<rv s="0"><v>0</v><v>1</v></rv>' }, '/data.xml'],
    ] as const)('%s 时仅在读取富值时失败', (_, options, path) => {
        const { cell } = book(options);
        expect(cell.value).toBeNull();
        expect(() => cell.richValue()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE', path }),
        );
    });

    it('单个部件的声明错误保留原错误码，悬空关系在门面保留底层原因', () => {
        const malformed = book({ structures: localImage(imageKey, 't="bad"') });
        expect(() => malformed.cell.richValue()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_RICH_VALUE_STRUCTURE',
                path: '/structure.xml',
            }),
        );
        const { wb, cell } = book({ omitPart: 'data.xml' });
        const cause = expect.objectContaining({
            code: 'INVALID_RICH_VALUE_DATA',
            path: '/data.xml',
        });
        expect(() => wb.parts.richValueData()).toThrowError(cause);
        expect(() => cell.richValue()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE', cause }),
        );
    });

    it('富值和图片均可在首次解引用失败后重试', () => {
        const { wb, cell } = book();
        vi.spyOn(wb.parts, 'richValueStructure').mockReturnValueOnce(undefined);
        expect(() => cell.richValue()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE' }),
        );
        const rv = cell.richValue();
        expect(rv).toBeInstanceOf(FRichValue);
        const load = vi.spyOn(wb.parts, 'richValueRels').mockReturnValueOnce(undefined);
        expect(() => rv?.imagePart()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE' }),
        );
        expect(cell.richValue()).toBe(rv);
        expect(rv?.imagePart()?.path).toBe('/test.png');
        expect(load).toHaveBeenCalledTimes(2);
    });
});

describe('富值内嵌图片', () => {
    it('大小写不同的双键优先精确匹配，图片索引与 imagePart() 一致', () => {
        const lower = imageKey.toLowerCase();
        const { wb } = book();
        // Part Model 解析时会拒绝这组双键，直接构造门面验证查询优先级。
        const rv = new FRichValue(
            0,
            { s: 0, fb: undefined, v: ['5', '0'] },
            {
                t: '_localImage',
                k: [
                    { n: lower, t: 'i' },
                    { n: imageKey, t: 'i' },
                ],
            },
            '/data.xml',
            '/structure.xml',
            wb.parts.richValueRels,
        );
        expect(rv.property(imageKey)?.rawValue).toBe('0');
        expect(rv.property(lower)?.rawValue).toBe('5');
        expect(rv.property(imageKey.toUpperCase())).toBe(rv.properties[0]);
        expect(rv.imagePart()?.path).toBe('/test.png');
    });

    it('按键位而非固定首项读取图片索引，支持 Strict 图片关系', () => {
        const { cell } = book({
            structures: `<s t="_localImage"><k n="Text" t="s"/><k n="${imageKey}" t="i"/></s>`,
            values: '<rv s="0"><v>说明</v><v>0</v></rv>',
            imageRel: rel('pic', `${OFFICE_REL_STRICT_NS}/image`, 'test.png'),
        });
        expect(cell.richValue()?.imagePart()?.path).toBe('/test.png');
    });

    it.each([
        ['缺少标识键', localImage('Other')],
        ['键名大小写错误', localImage(imageKey.toLowerCase())],
        ['省略键类型', localImage(imageKey, '')],
        ['键类型为引用', localImage(imageKey, 't="r"')],
    ])('%s 时拒绝解引用', (_, structures) => {
        const { wb, cell } = book({ structures });
        const load = vi.spyOn(wb.parts, 'richValueRels');
        const rv = cell.richValue();
        expect(rv?.properties[0]?.rawValue).toBe('0');
        expect(() => rv?.imagePart()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE', path: '/structure.xml' }),
        );
        expect(load).not.toHaveBeenCalled();
    });

    it.each(['', ' ', '-1', '0.0', '1e0', '0x0', '0a', '4294967296'])(
        '拒绝非法标识 "%s"',
        (raw) => {
            const { wb, cell } = book({ values: value(raw) });
            const load = vi.spyOn(wb.parts, 'richValueRels');
            const rv = cell.richValue();
            expect(rv?.property(imageKey.toLowerCase())?.rawValue).toBe(raw);
            expect(() => rv?.imagePart()).toThrowError(
                expect.objectContaining({ code: 'INVALID_RICH_VALUE', path: '/data.xml' }),
            );
            expect(load).not.toHaveBeenCalled();
        },
    );

    it.each([
        ['未声明图片关系表', { omitLink: 'images.xml' }, '/data.xml'],
        ['缺少图片关系表', { omitPart: 'images.xml' }, '/images.xml'],
        ['图片索引越界', { values: value('1') }, '/images.xml'],
        ['缺少关系文件', { omitPart: '_rels/images.xml.rels' }, '/images.xml'],
        ['关系 ID 悬空', { imageRel: rel('other', imageType, 'test.png') }, '/images.xml'],
        [
            '指向外部图片',
            {
                imageRel: rel(
                    'pic',
                    imageType,
                    'https://example.org/test.png',
                    'TargetMode="External"',
                ),
            },
            '/images.xml',
        ],
        ['关系类型错误', { imageRel: rel('pic', 'urn:other/image', 'test.png') }, '/images.xml'],
        ['图片文件缺失', { omitPart: 'test.png' }, '/test.png'],
    ] as const)('%s 时仍能检查原始图片索引', (_, options, path) => {
        const { wb, cell } = book(options);
        const load = vi.spyOn(wb.parts, 'richValueRels');
        const rv = cell.richValue();
        expect(rv?.property(imageKey)?.rawValue).toBe(rv?.partModel.v[0]);
        expect(load).not.toHaveBeenCalled();
        expect(() => rv?.imagePart()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE', path }),
        );
    });
});
