import { PartStore } from '@ooxml-inspector/drawingml';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { type VolatileDependenciesPart, XlsxError, openWorkbook } from '../../../src/index.js';
import { parseVolatileDependenciesPart } from '../../../src/parts/volatile-dependencies/index.js';

const code = 'INVALID_VOLATILE_DEPENDENCIES';
const path = '/xl/volatileDependencies.xml';
const ref = '<tr r="A1" s="1"/>';
const topic = `<tp><v>42.5</v>${ref}</tp>`;
const main = `<main first="prog.rtd">${topic}</main>`;
const group = `<volType type="realTimeData">${main}</volType>`;
const root = (body: string, ns = SPREADSHEET_NS) => `<volTypes xmlns="${ns}">${body}</volTypes>`;
const withTopic = (body: string) => root(group.replace(topic, `<tp>${body}</tp>`));
const relationship = (ns = OFFICE_REL_NS, id = 'v') =>
    `<Relationship Id="${id}" Type="${ns}/volatileDependencies" Target="volatileDependencies.xml"/>`;

function book(xml = root(group), rels = relationship(), strict = false) {
    const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const office = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const relationships = (body: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
        );
    return openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
            <Override PartName="${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.volatileDependencies+xml"/>
        </Types>`),
            '_rels/.rels': relationships(
                `<Relationship Id="wb" Type="${office}/officeDocument" Target="xl/workbook.xml"/>`,
            ),
            'xl/workbook.xml': strToU8(
                `<workbook xmlns="${ns}" xmlns:r="${office}"><sheets><sheet name="A" sheetId="1" r:id="s"/></sheets></workbook>`,
            ),
            'xl/_rels/workbook.xml.rels': relationships(
                `<Relationship Id="s" Type="${office}/worksheet" Target="sheet.xml"/>${rels}`,
            ),
            'xl/sheet.xml': strToU8(`<worksheet xmlns="${ns}"><sheetData/></worksheet>`),
            'xl/volatileDependencies.xml': strToU8(xml),
        }),
    );
}

describe('工作簿易失依赖', () => {
    it.each([false, true])('按原序保留分组、缓存文本、子主题、引用与扩展，Strict=%s', (strict) => {
        const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
        const xml = `<volTypes xmlns="${ns}" xmlns:x="urn:custom"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x">
            <volType type="realTimeData">
                <main first="prog_x002E_rtd">
                    <tp t="e"><v>#N/A</v><stp/><stp>topic_x0033_</stp>${ref}<tr r="b2" s="4294967295"/></tp>
                    <tp x:t="s"><v>42.5</v>${ref}</tp>
                    <tp t="n"><v>42.5</v>${ref}</tp>
                </main>
                <main first="">
                    <tp t="b"><v>1</v>${ref}</tp>
                    <tp t="s"><v xml:space="preserve"> _x0041_&amp;B </v><tr r="C3" s=" +000 "/></tp>
                </main>
            </volType>
            <volType type="olapFunctions">
                <main first="ThisWorkbookDataModel"><tp t="e"><v>#N/A</v><stp>1</stp><tr r="A3" s="1"/></tp></main>
            </volType>
            <extLst><ext uri="custom"><x:data/></ext></extLst>
        </volTypes>`;
        const wb = book(xml, relationship(strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS), strict);
        const part: VolatileDependenciesPart | undefined = wb.parts.volatileDependencies();
        if (!part) expect.fail('缺少易失依赖');
        expect(part.path).toBe(path);
        expect(part.rawPart).toBe(wb.rawPackage.part(path));
        const a1 = { r: 'A1', s: 1 };
        expect(part.volTypes).toStrictEqual([
            {
                type: 'realTimeData',
                mains: [
                    {
                        first: 'prog.rtd',
                        topics: [
                            {
                                t: 'e',
                                v: '#N/A',
                                subtopics: ['', 'topic3'],
                                refs: [a1, { r: 'b2', s: 4294967295 }],
                            },
                            { t: undefined, v: '42.5', subtopics: [], refs: [a1] },
                            { t: 'n', v: '42.5', subtopics: [], refs: [a1] },
                        ],
                    },
                    {
                        first: '',
                        topics: [
                            { t: 'b', v: '1', subtopics: [], refs: [a1] },
                            { t: 's', v: ' A&B ', subtopics: [], refs: [{ r: 'C3', s: 0 }] },
                        ],
                    },
                ],
            },
            {
                type: 'olapFunctions',
                mains: [
                    {
                        first: 'ThisWorkbookDataModel',
                        topics: [
                            { t: 'e', v: '#N/A', subtopics: ['1'], refs: [{ r: 'A3', s: 1 }] },
                        ],
                    },
                ],
            },
        ]);
        expect(part.extLst).toMatchObject([{ type: 'unknown', uri: 'custom' }]);
        expect(part.extLst[0]?.node.rawStr()).toBe('<ext uri="custom"><x:data/></ext>');
        expect(part.xmlDocument().root.rawStr()).toBe(xml);
        expect(part.xmlDocument()).toBe(part.xmlDocument());
    });

    it('区分空值和缺失值，允许省略子主题和扩展', () => {
        const part = book(withTopic(`<v/>${ref}`)).parts.volatileDependencies();
        expect(part?.volTypes[0]?.mains[0]?.topics[0]?.v).toBe('');
        expect(part?.extLst).toEqual([]);
    });

    it.each([
        `<other xmlns="${SPREADSHEET_NS}"/>`,
        root(group, 'urn:other'),
        `<volTypes xmlns="${SPREADSHEET_NS}"/>`,
        root('<extLst/>'),
        root(`${group}<extLst/>${group}`),
        root(`${group}<extLst/><extLst/>`),
        root(`${group}<other/>`),
        root(`${group}<extLst><other/></extLst>`),
        root(
            `${group}<volType xmlns="${SPREADSHEET_STRICT_NS}" type="realTimeData">${main}</volType>`,
        ),
        root(`${group}<extLst xmlns="${SPREADSHEET_NS}"/>`, SPREADSHEET_STRICT_NS),
        root(`${group}<extLst><ext xmlns="${SPREADSHEET_STRICT_NS}"/></extLst>`),
        root(
            group.replace(
                '</volType>',
                `<main xmlns="${SPREADSHEET_STRICT_NS}" first="x">${topic}</main></volType>`,
            ),
        ),
        withTopic(`<v/><stp xmlns="${SPREADSHEET_STRICT_NS}"/>${ref}`),
        root(`<volType>${main}</volType>`),
        root(group.replace('realTimeData', 'rtd')),
        root('<volType type="realTimeData"/>'),
        root(group.replace(main, `${main}<other/>`)),
        root(group.replace(' first="prog.rtd"', '')),
        root(group.replace(main, '<main first="x"/>')),
        root(group.replace(topic, `${topic}<other/>`)),
        root(group.replace('<tp>', '<tp t="str">')),
        withTopic(''),
        withTopic(ref),
        withTopic('<v/>'),
        withTopic('<v/><stp/>'),
        withTopic(`<v/><v/>${ref}`),
        withTopic(`<stp/><v/>${ref}`),
        withTopic(`${ref}<v/>${ref}`),
        withTopic(`<v/>${ref}<stp/>`),
        withTopic(`<v/>${ref}<other/>`),
        withTopic(`<v><x/></v>${ref}`),
        withTopic(`<v/><stp><x/></stp>${ref}`),
        withTopic('<v/><tr r="A1" s="1"><x/></tr>'),
        withTopic('<v/><tr r="A1" s="1">text</tr>'),
        withTopic('<v/><tr s="1"/>'),
        withTopic('<v/><tr r="A1" i="1"/>'),
        ...['', '-1', '1.5', '4294967296', '&#xA0;1'].map((s) =>
            withTopic(`<v/><tr r="A1" s="${s}"/>`),
        ),
    ])('拒绝非法结构、混用命名空间或属性错误 %#', (xml) => {
        const wb = book(xml);
        expect(() => wb.parts.volatileDependencies()).toThrowError(
            expect.objectContaining({ name: 'XlsxError', code, path }),
        );
    });

    it.each(['', 'A0', 'A1:B2', 'bad'])('非法坐标单独报告原文 %s', (cellRef) => {
        const wb = book(withTopic(`<v/><tr r="${cellRef}" s="1"/>`));
        expect(() => wb.parts.volatileDependencies()).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF', path, cellRef }),
        );
    });

    it.each(['', relationship('urn:other')])(
        '无匹配关系时缓存缺失结果，不根据路径加载 %#',
        (rels) => {
            const wb = book('<bad/>', rels);
            const reads = vi.spyOn(wb.rawPart, 'relationships');
            expect(wb.parts.volatileDependencies()).toBeUndefined();
            expect(wb.parts.volatileDependencies()).toBeUndefined();
            expect(reads).toHaveBeenCalledTimes(1);
        },
    );

    it.each([
        [relationship() + relationship(OFFICE_REL_STRICT_NS, 'v2'), '/xl/workbook.xml'],
        [relationship().replace('Target=', 'TargetMode="External" Target='), '/xl/workbook.xml'],
        [relationship().replace('volatileDependencies.xml', 'missing.xml'), '/xl/missing.xml'],
    ])('重复、外部或悬空关系在访问时失败，可重试 %#', (rels, path) => {
        const wb = book(root(group), rels);
        const reads = vi.spyOn(wb.rawPart, 'relationships');
        for (let i = 0; i < 2; i++) {
            expect(() => wb.parts.volatileDependencies()).toThrowError(
                expect.objectContaining({ code, path }),
            );
        }
        expect(reads).toHaveBeenCalledTimes(2);
    });

    it('透出 XML 语法错误，解析失败后允许重试，成功后通过 PartStore 缓存', () => {
        const wb = book();
        const raw = wb.rawPackage.part(path);
        if (!raw) expect.fail('缺少易失依赖');
        const reads = vi
            .spyOn(raw, 'bytes')
            .mockReturnValueOnce(strToU8('<bad:xml/>'))
            .mockReturnValueOnce(strToU8(root('')));
        expect(() => wb.parts.volatileDependencies()).toThrow(XmlError);
        expect(() => wb.parts.volatileDependencies()).toThrow(XlsxError);
        const load = vi.spyOn(PartStore.prototype, 'load');
        try {
            const part = wb.parts.volatileDependencies();
            expect(load).toHaveBeenCalledWith(raw, parseVolatileDependenciesPart);
            expect(part?.rawPart).toBe(raw);
            expect(wb.parts.volatileDependencies()).toBe(part);
            expect(load).toHaveBeenCalledTimes(1);
            expect(reads).toHaveBeenCalledTimes(3);
        } finally {
            load.mockRestore();
        }
    });
});
