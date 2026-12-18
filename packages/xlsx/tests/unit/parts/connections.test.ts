import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XR16 = 'http://schemas.microsoft.com/office/spreadsheetml/2017/revision16';
const attrs = 'id="1" refreshedVersion="8"';
function book(body: string, strict = false, targets = ['dir/custom.xml']) {
    const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const links = targets
        .map(
            (t, i) =>
                `<Relationship Id="c${i}" Type="${rel}/connections" Target="${t}" ${t.startsWith('https:') ? 'TargetMode="External"' : ''}/>`,
        )
        .join('');
    return openWorkbook(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
            ),
            '_rels/.rels': strToU8(
                `<Relationships xmlns="${REL}"><Relationship Id="r" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            ),
            'xl/workbook.xml': strToU8(
                `<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="s"/></sheets></workbook>`,
            ),
            'xl/_rels/workbook.xml.rels': strToU8(
                `<Relationships xmlns="${REL}"><Relationship Id="s" Type="${rel}/worksheet" Target="s.xml"/>${links}</Relationships>`,
            ),
            'xl/s.xml': strToU8(`<worksheet xmlns="${ns}"><sheetData/></worksheet>`),
            'xl/connections.xml': strToU8('<wrong/>'),
            'xl/dir/custom.xml': strToU8(
                `<connections xmlns="${ns}" xmlns:x="urn:other" xmlns:rev="${XR16}">${body}</connections>`,
            ),
        }),
    );
}
describe('工作簿连接', () => {
    it.each([0, 3, 4, 4294967295])('保留重连方式 %i', (value) => {
        const wb = book(`<connection ${attrs} reconnectionMethod="${value}"/>`);
        expect(wb.parts.connections()?.connections[0]?.reconnectionMethod).toBe(value);
    });

    it('仅按关系加载，省略、显式默认值、同名外部元素和命名空间分别处理', () => {
        expect(book('', false, []).parts.connections()).toBeUndefined();
        const wb = book(
            `<x:connection/><connection id=" +002 " refreshedVersion="255" x:uid="u" name="R_x000A_S">
 <dbPr connection="local"/><x:textPr/><extLst><ext uri="urn:test"><x:a/></ext></extLst></connection>
 <connection id="0" refreshedVersion="0" new="0" savePassword="false" keepAlive="1" interval="0" credentials="integrated" rev:uid=" {9677CD70-53F0-5F4E-8304-4FBA84B93A77} " reconnectionMethod="1"><textPr/></connection>`,
            true,
        );
        const part = wb.parts.connections();
        expect(part?.path).toBe('/xl/dir/custom.xml');
        expect(part?.rawPart).toBe(wb.rawPackage.part('/xl/dir/custom.xml'));
        expect(wb.parts.connections()).toBe(part);
        expect(part?.xmlDocument()).toBe(part?.xmlDocument());
        expect(part?.xmlDocument().findFirst('dbPr')?.attr('connection')).toBe('local');
        expect(part?.connections).toMatchObject([
            {
                id: 2,
                name: 'R\nS',
                uid: undefined,
                refreshedVersion: 255,
                reconnectionMethod: undefined,
                textPr: undefined,
                keepAlive: undefined,
                extLst: [{ uri: 'urn:test', type: 'unknown' }],
            },
            {
                id: 0,
                name: undefined,
                uid: '{9677CD70-53F0-5F4E-8304-4FBA84B93A77}',
                refreshedVersion: 0,
                new: false,
                savePassword: false,
                keepAlive: true,
                interval: 0,
                credentials: 'integrated',
                reconnectionMethod: 1,
                textPr: { textFields: undefined, prompt: undefined },
                extLst: [],
            },
        ]);
        expect(part?.connections[0]?.extLst[0]?.node.child('a')?.namespace).toBe('urn:other');
    });

    it('保留文本导入的编码、分隔符、声明计数和零基位置', () => {
        const wb =
            book(`<connection ${attrs} sourceFile="a_x0020_b" type="6" name="Regions" minRefreshableVersion="0">
 <textPr codePage="65001" characterSet="UTF-8" delimiter="_x0009_" qualifier="none" decimal="." thousands=" " firstRow="4294967295">
 <textFields count="5"><textField/><textField type="general" position="0"/><textField type="YMD" position="8"/></textFields></textPr></connection>
 <connection id="4" refreshedVersion="2"><textPr fileType="mac" codePage="65001"><textFields><textField type="EMD"/></textFields></textPr></connection>`);
        expect(wb.parts.connections()?.connections).toMatchObject([
            {
                sourceFile: 'a b',
                type: 6,
                minRefreshableVersion: 0,
                textPr: {
                    sourceFile: undefined,
                    codePage: 65001,
                    characterSet: 'UTF-8',
                    delimiter: '\t',
                    qualifier: 'none',
                    decimal: '.',
                    thousands: ' ',
                    firstRow: 4294967295,
                    textFields: {
                        count: 5,
                        fields: [
                            { type: undefined, position: undefined },
                            { type: 'general', position: 0 },
                            { type: 'YMD', position: 8 },
                        ],
                    },
                },
            },
            {
                textPr: {
                    fileType: 'mac',
                    codePage: 65001,
                    textFields: { count: undefined, fields: [{ type: 'EMD' }] },
                },
            },
        ]);
    });

    it('数据模型连接保留类型码和扩展，已删除的连接仍保留必填属性', () => {
        const wb = book(`<connection ${attrs} type="102" name="Data">
 <extLst><ext uri="urn:sample"><x15:connection xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" id="a"><x15:rangePr sourceName="Data"/></x15:connection></ext></extLst>
 </connection><connection id="2" name="Old" refreshedVersion="1" deleted="1"/>`);
        const connections = wb.parts.connections()?.connections;
        expect(connections).toMatchObject([
            { type: 102, name: 'Data' },
            { id: 2, deleted: true, name: 'Old' },
        ]);
        expect(connections?.[0]?.extLst[0]?.node.findFirst('rangePr')?.attr('sourceName')).toBe(
            'Data',
        );
    });
    it.each([
        ['missing.xml'],
        ['connections.xml'],
        ['https://example.invalid/c.xml'],
        ['dir/custom.xml', 'dir/custom.xml'],
    ])('访问时才拒绝错误关系或根节点 %s', (...targets) => {
        const wb = book(`<connection ${attrs}/>`, false, targets);
        expect(wb.worksheetNames).toEqual(['S']);
        expect(wb.parts.connections).toThrowError(
            expect.objectContaining({ code: 'INVALID_CONNECTIONS' }),
        );
    });

    it('Strict 禁止 Transitional 专有的 codePage', () => {
        expect(
            book(`<connection ${attrs}><textPr codePage="65001"/></connection>`, true).parts
                .connections,
        ).toThrowError(expect.objectContaining({ code: 'INVALID_CONNECTIONS' }));
    });

    it.each([
        '',
        '<other/>',
        '<connection id="1"/>',
        '<connection name="Old" deleted="1"/>',
        '<connection refreshedVersion="2"/>',
        '<connection id="1" refreshedVersion="256"/>',
        `<connection ${attrs}/><connection id="+01" refreshedVersion="1"/>`,
        `<connection ${attrs} name="A"/><connection id="2" name="_x0041_" refreshedVersion="0"/>`,
        ...[
            'credentials=" stored "',
            'rev:uid="u"',
            'rev:uid="{9677cd70-53f0-5f4e-8304-4fba84b93a77}"',
            'rev:uid="&#160;{9677CD70-53F0-5F4E-8304-4FBA84B93A77}"',
            'background="yes"',
            'interval="&#160;1"',
            'minRefreshableVersion="-1"',
            'type="4294967296"',
            'reconnectionMethod="-1"',
            'reconnectionMethod="1.5"',
            'reconnectionMethod="4294967296"',
        ].map((a) => `<connection ${attrs} ${a}/>`),
        ...[
            '<other/>',
            '<dbPr/><dbPr/>',
            '<parameters/><textPr/>',
            '<textPr/><textPr/>',
            '<extLst><bad/></extLst>',
            '<textPr codePage="-1"/>',
            '<textPr fileType="win" characterSet="UTF-8"/>',
            '<textPr qualifier="double"/>',
            '<textPr fileType="linux"/>',
            '<textPr delimiter="ab"/>',
            '<textPr decimal=""/>',
            '<textPr tab="on"/>',
            '<textPr><textFields/></textPr>',
            '<textPr><textFields><textField/></textFields><textFields><textField/></textFields></textPr>',
            ...[
                '<other/>',
                '<textField type="mdy"/>',
                '<textField position="-1"/>',
                '<textField><other/></textField>',
            ].map((f) => `<textPr><textFields>${f}</textFields></textPr>`),
        ].map((c) => `<connection ${attrs}>${c}</connection>`),
    ])('拒绝非法连接声明 %s', (body) => {
        const wb = book(body);
        expect(wb.parts.connections).toThrowError(
            expect.objectContaining({ code: 'INVALID_CONNECTIONS', path: '/xl/dir/custom.xml' }),
        );
    });
});
