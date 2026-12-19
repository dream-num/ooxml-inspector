import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    X14,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const xml = (attrs = '', children = '') =>
    `<formControlPr xmlns="${X14}" xmlns:s="${SPREADSHEET_NS}" ${attrs}>${children}</formControlPr>`;
const control = (id: string) => `<control shapeId="1" r:id="${id}"/>`;
const rel = (id: string, target = 'custom/properties.xml', type = 'ctrlProp', external = false) =>
    `<Relationship Id="${id}" Type="${OFFICE_REL_NS}/${type}" Target="${target}" ${external ? 'TargetMode="External"' : ''}/>`;
const relationships = (body: string) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
function workbook(
    data = xml(),
    controls = control('a'),
    rels = rel('a'),
    extra: Record<string, string> = {},
) {
    const ns = `xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:test"`;
    const files: Record<string, string> = {
        '[Content_Types].xml':
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
        '_rels/.rels': relationships(rel('book', 'book.xml', 'officeDocument')),
        '_rels/book.xml.rels': relationships(rel('s', 'sheet.xml', 'worksheet')),
        'book.xml': `<workbook ${ns}><sheets><sheet name="A" sheetId="1" r:id="s"/></sheets></workbook>`,
        'sheet.xml': `<worksheet ${ns}><sheetData/>${controls ? `<controls>${controls}</controls>` : ''}</worksheet>`,
        '_rels/sheet.xml.rels': relationships(rels),
        'custom/properties.xml': data,
        ...extra,
    };
    return openWorkbook(
        zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)]))),
    );
}

function parts(...args: Parameters<typeof workbook>) {
    const sheet = workbook(...args).worksheetAt(0);
    if (!sheet) throw new Error('Missing worksheet');
    return sheet.parts;
}
const bad = (path = '/custom/properties.xml') =>
    expect.objectContaining({ code: 'INVALID_FORM_CONTROL_PROPERTIES', path });

it('单取和批取共用路径缓存，按各分支声明顺序保留重复位置，跳过嵌入控件关系', () => {
    const entries = `<m:AlternateContent><m:Choice Requires="v">${control('b')}${control('ax')}</m:Choice><m:Fallback>${control('a')}</m:Fallback></m:AlternateContent>${control('alias')}${control('b')}`;
    const p = parts(
        xml('objectType="Label"'),
        entries,
        rel('a') +
            rel('alias') +
            rel('b', 'b.xml') +
            rel('ax', 'ax.xml', 'control') +
            rel('orphan', 'unused.xml'),
        { 'b.xml': xml('objectType="GBox"'), 'ax.xml': '<other/>' },
    );
    expect(p.formControlProperties('orphan')).toBeUndefined();
    expect(p.formControlProperties('ax')).toBeUndefined();
    const a = p.formControlProperties('a');
    const all = p.formControlProperties();
    expect(all.map((x) => x.objectType)).toEqual(['GBox', 'Label', 'Label', 'GBox']);
    expect(all[0]).toBe(all[3]);
    expect(all[1]).toBe(a);
    expect(all[2]).toBe(a);
    expect(p.formControlProperties()).toBe(all);
    expect(a?.path).toBe('/custom/properties.xml');
    expect(a?.rawPart).toBe(p.worksheet.rawPart.resolveRel('a'));
    expect(a?.xmlDocument()).toBe(a?.xmlDocument());
    expect(a?.xmlDocument().root.name).toBe('formControlPr');
});
it('不同工作表分别解析同名关系，公用的目标只解析一次', () => {
    const ns = `xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"`;
    const wb = workbook(xml('objectType="Radio"'), control('a'), rel('a'), {
        'book.xml': `<workbook ${ns}><sheets><sheet name="A" sheetId="1" r:id="s"/><sheet name="B" sheetId="2" r:id="t"/></sheets></workbook>`,
        '_rels/book.xml.rels': relationships(
            rel('s', 'sheet.xml', 'worksheet') + rel('t', 'b.xml', 'worksheet'),
        ),
        'b.xml': `<worksheet ${ns}><sheetData/><controls>${control('a')}${control('shared')}</controls></worksheet>`,
        '_rels/b.xml.rels': relationships(rel('a', 'b-props.xml') + rel('shared')),
        'b-props.xml': xml('objectType="Button"'),
    });
    const a = wb.worksheet('A')?.parts;
    const b = wb.worksheet('B')?.parts;
    expect(a?.formControlProperties('a')?.objectType).toBe('Radio');
    expect(b?.formControlProperties('a')?.objectType).toBe('Button');
    expect(a?.formControlProperties('shared')).toBeUndefined();
    expect(b?.formControlProperties('shared')).toBe(a?.formControlProperties('a'));
});

it('没有引用时不扫描关系目标，不将 controlPr.r:id 当作控件引用', () => {
    expect(parts('<bad/>', '').formControlProperties()).toEqual([]);
    const pt = '<d:col>0</d:col><d:colOff>0</d:colOff><d:row>0</d:row><d:rowOff>0</d:rowOff>';
    const inner = `<controlPr r:id="unrelated"><anchor xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><from>${pt}</from><to>${pt}</to></anchor></controlPr>`;
    const p = parts(
        xml(),
        `<control shapeId="1" r:id="a">${inner}</control>`,
        rel('a') + rel('unrelated', 'unused.xml'),
    );
    expect(p.formControlProperties('unrelated')).toBeUndefined();
    expect(p.formControlProperties()).toHaveLength(1);
});
it('单取隔离坏目标，批量失败后不缓存残缺数组', () => {
    const p = parts(
        xml(),
        control('a') + control('broken'),
        rel('a') + rel('broken', 'missing.xml'),
    );
    const a = p.formControlProperties('a');
    expect(a?.objectType).toBeUndefined();
    expect(a?.extLst).toEqual([]);
    expect(() => p.formControlProperties()).toThrowError(bad('/missing.xml'));
    expect(() => p.formControlProperties()).toThrowError(bad('/missing.xml'));
    expect(p.formControlProperties('a')).toBe(a);
});
it.each([
    '',
    rel('a', 'p.xml', 'drawing'),
    rel('a', 'https://example.org/a', 'ctrlProp', true),
    rel('a').replace(OFFICE_REL_NS, OFFICE_REL_STRICT_NS),
])('缺失、错类型或外部关系在加载属性时定位到工作表 %#', (rels) => {
    const p = parts(xml(), control('a'), rels);
    expect(p.worksheet.controls).toHaveLength(1);
    expect(() => p.formControlProperties('a')).toThrowError(bad('/sheet.xml'));
    expect(() => p.formControlProperties()).toThrowError(bad('/sheet.xml'));
});
it('保留省略和空列表，解码公式，保留重复列表项、字面文本与两级扩展', () => {
    const ext = '<extLst><s:ext uri="u"><foo xmlns="urn:t"/></s:ext></extLst>';
    const body = `<itemLst><item val=""/><item val="A_x0042_"/><item val=""/>${ext}</itemLst>${ext}`;
    const p = parts(
        xml(
            'objectType=" Drop " dropStyle="combo" fmlaRange="Name_x0020_A" fmlaLink="$A$1" sel="42" dropLines=" 00003 " colored="0"',
            body,
        ),
    ).formControlProperties('a');
    expect(p).toMatchObject({
        objectType: 'Drop',
        dropStyle: 'combo',
        fmlaRange: 'Name A',
        fmlaLink: '$A$1',
        sel: 42,
        dropLines: 3,
        colored: false,
        seltype: undefined,
        itemLst: { items: [{ val: '' }, { val: 'A_x0042_' }, { val: '' }] },
    });
    for (const host of [p, p?.itemLst])
        expect(host?.extLst[0]?.node.child('foo')?.namespace).toBe('urn:t');
    expect(parts(xml('', '<itemLst/>')).formControlProperties('a')?.itemLst).toEqual({
        items: [],
        extLst: [],
    });
    expect(parts().formControlProperties('a')?.itemLst).toBeUndefined();
});
it.each(['multi', 'extended'])('按原文保留 %s 多选索引和空字符串', (mode) => {
    for (const text of ['', '3', '01, 3,1']) {
        const p = parts(
            xml(`objectType="List" seltype="${mode}" multiSel="${text}" sel="2"`),
        ).formControlProperties('a');
        expect(p).toMatchObject({ multiSel: text, sel: 2, seltype: mode });
    }
});
it('按声明读取多选和内联列表，不推断控件的有效选择', () => {
    for (const attrs of [
        'objectType="List"',
        'objectType="List" seltype="single"',
        'objectType="Scroll"',
    ]) {
        const p = parts(xml(`${attrs} multiSel="3"`)).formControlProperties('a');
        expect(p?.multiSel).toBe('3');
        expect(p?.seltype).toBe(attrs.includes('single') ? 'single' : undefined);
    }
    const scroll = parts(xml('objectType="Scroll"', '<itemLst><item val="x"/></itemLst>'));
    expect(scroll.formControlProperties('a')?.itemLst?.items).toEqual([{ val: 'x' }]);
});
it('覆盖编辑框、按钮、文本对齐和控件范围声明', () => {
    const parse = (s: string) => parts(xml(s)).formControlProperties('a');
    expect(
        parse(
            'objectType="EditBox" multiLine="1" passwordEdit="true" verticalBar="0" editVal=" number " fmlaTxbx="Text_x0020_1"',
        ),
    ).toMatchObject({
        multiLine: true,
        passwordEdit: true,
        verticalBar: false,
        editVal: 'number',
        fmlaTxbx: 'Text 1',
    });
    expect(
        parse(
            'objectType="Button" justLastX="true" textHAlign="center" textVAlign="bottom" lockText="0"',
        ),
    ).toMatchObject({
        justLastX: true,
        textHAlign: 'center',
        textVAlign: 'bottom',
        lockText: false,
    });
    expect(parse('objectType="GBox" fmlaGroup="$C$1"')).toMatchObject({ fmlaGroup: '$C$1' });
    expect(parse('objectType="Dialog"')?.objectType).toBe('Dialog');
    expect(parse('objectType="Drop" widthMin="4294967295" noThreeD2="1"')).toMatchObject({
        widthMin: 4294967295,
        noThreeD2: true,
    });
    expect(
        parse('objectType="Scroll" inc="+30000" min="0" max="30000" page="0" val="40000" dx="10"'),
    ).toMatchObject({ inc: 30000, min: 0, max: 30000, page: 0, val: 40000, dx: 10 });
});
it.each(['dropLines', 'inc', 'min', 'max', 'page'])('保留 %s 的无符号整数声明', (name) => {
    for (const value of [0, 30001, 4294967295]) {
        expect(parts(xml(`${name}="${value}"`)).formControlProperties('a')).toMatchObject({
            [name]: value,
        });
    }
});
it.each([
    '<formControlPr/>',
    `<formControlPr xmlns="${SPREADSHEET_NS}"/>`,
    `<other xmlns="${X14}"/>`,
    ...[
        'objectType="Checkbox"',
        'checked="on"',
        'dropStyle="drop"',
        'seltype="Multi"',
        'textHAlign=" left "',
        'textVAlign="none"',
        'editVal="date"',
        'sel="-1"',
        'dx="4294967296"',
        'colored="&#160;0"',
        'val="&#160;1"',
        'passwordEdit="yes"',
        'seltype="multi" multiSel="0"',
        'seltype="extended" multiSel="1,,2"',
        'seltype="multi" multiSel="x"',
        ...['dropLines', 'inc', 'min', 'max', 'page'].map((a) => `${a}="4294967296"`),
        'max="-1"',
        'inc="1.5"',
    ].map((s) => xml(s)),
    ...[
        '<item/>',
        '<itemLst/><itemLst/>',
        '<extLst/><itemLst/>',
        '<extLst/><extLst/>',
        '<itemLst><item/></itemLst>',
        '<itemLst><item val="A"><item/></item></itemLst>',
        '<itemLst><extLst/><item val="x"/></itemLst>',
        '<itemLst><extLst/><extLst/></itemLst>',
        '<itemLst><s:item val="x"/></itemLst>',
        '<extLst><s:bad/></extLst>',
    ].map((body) => xml('', body)),
])('按需读取时拒绝非法控件属性或子元素 %#', (data) => {
    const p = parts(data);
    expect(p.worksheet.controls).toHaveLength(1);
    expect(() => p.formControlProperties('a')).toThrowError(bad());
});
