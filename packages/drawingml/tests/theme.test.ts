import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
    parseThemeOverridePart,
    parseThemePart,
} from '../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

const MINIMAL_FMT_SCHEME = `<a:fmtScheme name="Office">
    <a:fillStyleLst><a:noFill/><a:noFill/><a:noFill/></a:fillStyleLst>
    <a:lnStyleLst><a:ln/><a:ln/><a:ln/></a:lnStyleLst>
    <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
    <a:bgFillStyleLst><a:noFill/><a:noFill/><a:noFill/></a:bgFillStyleLst>
</a:fmtScheme>`;

const MINIMAL_FONT_SCHEME = `<a:fontScheme name="Office">
    <a:majorFont>
        <a:latin typeface="Aptos Display" panose="02110004020202020204" pitchFamily="34" charset="0"/>
        <a:ea typeface=""/>
        <a:cs typeface=""/>
        <a:font script="Hans" typeface="等线 Light"/>
    </a:majorFont>
    <a:minorFont>
        <a:latin typeface="Aptos Narrow"/>
        <a:ea typeface=""/>
        <a:cs typeface=""/>
    </a:minorFont>
</a:fontScheme>`;

function makeColorSlots(strict = false): string {
    const pct = (n: number) => (strict ? `${n}%` : String(n * 1000));
    return `
        <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
        <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
        <a:dk2><a:srgbClr val="0E2841"><a:tint val="${pct(50)}"/><a:gamma/></a:srgbClr></a:dk2>
        <a:lt2><a:scrgbClr r="${pct(10)}" g="${pct(20)}" b="${pct(30)}"/></a:lt2>
        <a:accent1><a:hslClr hue="1200000" sat="${pct(50)}" lum="${pct(40)}"><a:hueOff val="-60000"/></a:hslClr></a:accent1>
        <a:accent2><a:prstClr val="cornflowerBlue"><a:alpha val="${pct(80)}"/></a:prstClr></a:accent2>
        <a:accent3><a:schemeClr val="phClr"><a:lumMod val="${pct(110)}"/><a:shade val="${pct(75)}"/></a:schemeClr></a:accent3>
        <a:accent4><a:srgbClr val="0F9ED5"/></a:accent4>
        <a:accent5><a:srgbClr val="A02B93"/></a:accent5>
        <a:accent6><a:srgbClr val="4EA72E"/></a:accent6>
        <a:hlink><a:srgbClr val="467886"/></a:hlink>
        <a:folHlink><a:srgbClr val="96607D"/></a:folHlink>
    `;
}

function makeThemePart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/theme/theme1.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/theme/theme1.xml');
    if (part === undefined) {
        throw new Error('missing theme part');
    }
    return part;
}

function expectThemeError(xml: string): void {
    try {
        parseThemePart(makeThemePart(xml));
        expect.unreachable(`expected INVALID_THEME for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(DrawingMlError);
        expect((err as DrawingMlError).code).toBe('INVALID_THEME');
    }
}

describe('drawingml/theme (parseThemePart & color primitives)', () => {
    it('faithfully parses Transitional & Strict ThemePart with all 6 color models, transforms, extra schemes, and custClrLst', () => {
        const transXml = `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}" name="Office Theme">
            <a:themeElements>
                <a:clrScheme name="Office">${makeColorSlots(false)}</a:clrScheme>
                ${MINIMAL_FONT_SCHEME}
                ${MINIMAL_FMT_SCHEME}
            </a:themeElements>
            <a:objectDefaults/>
            <a:extraClrSchemeLst>
                <a:extraClrScheme>
                    <a:clrScheme name="Alt">${makeColorSlots(false)}</a:clrScheme>
                    <a:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
                </a:extraClrScheme>
            </a:extraClrSchemeLst>
            <a:custClrLst>
                <a:custClr name="Brand"><a:srgbClr val="112233"/></a:custClr>
            </a:custClrLst>
            <a:extLst/>
        </a:theme>`;

        const part = makeThemePart(transXml);
        const parsed = parseThemePart(part);

        expect(parsed.path).toBe('/xl/theme/theme1.xml');
        expect(parsed.rawPart).toBe(part);
        expect(parsed.name).toBe('Office Theme');
        expect(parsed.themeElements.clrScheme.dk1).toEqual({
            type: 'sysClr',
            val: 'windowText',
            lastClr: '000000',
            transforms: [],
        });
        expect(parsed.themeElements.clrScheme.dk2).toEqual({
            type: 'srgbClr',
            val: '0E2841',
            transforms: [{ type: 'tint', val: 50000 }, { type: 'gamma' }],
        });
        expect(parsed.themeElements.clrScheme.lt2).toEqual({
            type: 'scrgbClr',
            r: 10000,
            g: 20000,
            b: 30000,
            transforms: [],
        });
        expect(parsed.themeElements.clrScheme.accent1).toEqual({
            type: 'hslClr',
            hue: 1200000,
            sat: 50000,
            lum: 40000,
            transforms: [{ type: 'hueOff', val: -60000 }],
        });
        expect(parsed.themeElements.clrScheme.accent2).toEqual({
            type: 'prstClr',
            val: 'cornflowerBlue',
            transforms: [{ type: 'alpha', val: 80000 }],
        });
        expect(parsed.themeElements.clrScheme.accent3).toEqual({
            type: 'schemeClr',
            val: 'phClr',
            transforms: [
                { type: 'lumMod', val: 110000 },
                { type: 'shade', val: 75000 },
            ],
        });
        expect(parsed.themeElements.fontScheme.majorFont.latin).toEqual({
            typeface: 'Aptos Display',
            panose: '02110004020202020204',
            pitchFamily: 34,
            charset: 0,
        });
        expect(parsed.themeElements.fontScheme.majorFont.fonts).toEqual([
            { script: 'Hans', typeface: '等线 Light' },
        ]);
        expect(parsed.themeElements.fmtScheme.name).toBe('Office');
        expect(parsed.themeElements.fmtScheme.fillStyleLst).toEqual([
            { type: 'noFill' },
            { type: 'noFill' },
            { type: 'noFill' },
        ]);
        expect(parsed.themeElements.fmtScheme.lnStyleLst).toHaveLength(3);
        expect(parsed.themeElements.fmtScheme.lnStyleLst[0]?.w).toBeUndefined();
        expect(parsed.themeElements.fmtScheme.effectStyleLst).toHaveLength(3);
        expect(parsed.extraClrSchemeLst).toHaveLength(1);
        expect(parsed.extraClrSchemeLst[0]?.clrMap?.bg1).toBe('lt1');
        expect(parsed.custClrLst).toEqual([
            { name: 'Brand', color: { type: 'srgbClr', val: '112233', transforms: [] } },
        ]);

        const doc = parsed.xmlDocument();
        expect(doc.root.name).toBe('theme');
        expect(parsed.xmlDocument()).toBe(doc);

        const strictXml = `<a:theme xmlns:a="${DRAWINGML_MAIN_STRICT_NS}">
            <a:themeElements>
                <a:clrScheme name="Strict">${makeColorSlots(true).replace('lumMod val="110%"', 'lumMod val="12.3456%"')}</a:clrScheme>
                ${MINIMAL_FONT_SCHEME}
                ${MINIMAL_FMT_SCHEME}
            </a:themeElements>
        </a:theme>`;
        const strictParsed = parseThemePart(makeThemePart(strictXml));
        expect(strictParsed.name).toBeUndefined();
        expect(strictParsed.themeElements.clrScheme.dk2).toEqual({
            type: 'srgbClr',
            val: '0E2841',
            transforms: [{ type: 'tint', val: 50000 }, { type: 'gamma' }],
        });
        expect(strictParsed.themeElements.clrScheme.accent3).toEqual({
            type: 'schemeClr',
            val: 'phClr',
            transforms: [
                { type: 'lumMod', val: 12345.6 },
                { type: 'shade', val: 75000 },
            ],
        });
    });

    it('fails fast on invalid theme structure, Strict non-% percentage, bad colors, and short fmtScheme lists', () => {
        expectThemeError(`<a:notTheme xmlns:a="${DRAWINGML_MAIN_NS}"/>`);
        expectThemeError(`<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"/>`);
        // Strict forbids integer percentage without '%'
        expectThemeError(
            `<a:theme xmlns:a="${DRAWINGML_MAIN_STRICT_NS}"><a:themeElements><a:clrScheme name="S">${makeColorSlots(false)}</a:clrScheme>${MINIMAL_FONT_SCHEME}${MINIMAL_FMT_SCHEME}</a:themeElements></a:theme>`,
        );
        // Out-of-order themeElements children
        expectThemeError(
            `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"><a:themeElements>${MINIMAL_FONT_SCHEME}<a:clrScheme name="O">${makeColorSlots(false)}</a:clrScheme>${MINIMAL_FMT_SCHEME}</a:themeElements></a:theme>`,
        );
        // Missing folHlink slot
        expectThemeError(
            `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"><a:themeElements><a:clrScheme name="O"><a:dk1><a:srgbClr val="000000"/></a:dk1></a:clrScheme>${MINIMAL_FONT_SCHEME}${MINIMAL_FMT_SCHEME}</a:themeElements></a:theme>`,
        );
        // Invalid hex RGB
        expectThemeError(
            `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"><a:themeElements><a:clrScheme name="O">${makeColorSlots(false).replace('0E2841', 'ZZZZZZ')}</a:clrScheme>${MINIMAL_FONT_SCHEME}${MINIMAL_FMT_SCHEME}</a:themeElements></a:theme>`,
        );
        // Invalid pitchFamily (out of xsd:byte range)
        expectThemeError(
            `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"><a:themeElements><a:clrScheme name="O">${makeColorSlots(false)}</a:clrScheme>${MINIMAL_FONT_SCHEME.replace('pitchFamily="34"', 'pitchFamily="128"')}${MINIMAL_FMT_SCHEME}</a:themeElements></a:theme>`,
        );
        // Fewer than 3 fill styles
        expectThemeError(
            `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"><a:themeElements><a:clrScheme name="O">${makeColorSlots(false)}</a:clrScheme>${MINIMAL_FONT_SCHEME}<a:fmtScheme><a:fillStyleLst><a:noFill/><a:noFill/></a:fillStyleLst><a:lnStyleLst><a:ln/><a:ln/><a:ln/></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:noFill/><a:noFill/><a:noFill/></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`,
        );
        // <a:ext> requires uri per CT_OfficeArtExtension
        expectThemeError(
            `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"><a:themeElements><a:clrScheme name="O">${makeColorSlots(false)}</a:clrScheme>${MINIMAL_FONT_SCHEME}${MINIMAL_FMT_SCHEME}</a:themeElements><a:extLst><a:ext><custom/></a:ext></a:extLst></a:theme>`,
        );
    });

    it('preserves <a:extLst> entries as unknown XmlNode extensions with inherited namespaces and allows explicit empty uri', () => {
        const parsed = parseThemePart(
            makeThemePart(
                `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:x14="urn:example:x14"><a:themeElements><a:clrScheme name="O">${makeColorSlots(false)}</a:clrScheme>${MINIMAL_FONT_SCHEME}${MINIMAL_FMT_SCHEME}</a:themeElements><a:extLst><a:ext uri="{1234}"><x14:flag v="1"/></a:ext><a:ext uri=""/><a:ext uri="  "/></a:extLst></a:theme>`,
            ),
        );
        expect(parsed.extLst).toHaveLength(3);
        const first = parsed.extLst[0];
        if (first?.type !== 'unknown') expect.unreachable();
        expect(first.uri).toBe('{1234}');
        expect(first.node.child('flag', 'urn:example:x14')?.attr('v')).toBe('1');
        expect(first.node.rawStr()).toBe('<a:ext uri="{1234}"><x14:flag v="1"/></a:ext>');
        expect(parsed.extLst[1]?.uri).toBe('');
        expect(parsed.extLst[2]?.uri).toBe('');
    });
});

function themeWithStyles(styles: string, strict = false) {
    const ns = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
    return makeThemePart(`<a:theme xmlns:a="${ns}" xmlns:x="urn:other">
        <a:themeElements>
            <a:clrScheme name="Office">${makeColorSlots(strict)}</a:clrScheme>
            ${MINIMAL_FONT_SCHEME}
            ${styles}
        </a:themeElements>
    </a:theme>`);
}

describe('主题样式矩阵', () => {
    it('保留多于三项的填充和线条、重复项、图片引用及显式零值', () => {
        const styles = MINIMAL_FMT_SCHEME.replace(' name="Office"', '')
            .replace(
                '<a:fillStyleLst>',
                `<a:fillStyleLst><x:noFill/><a:grpFill/><a:solidFill/>
                 <a:pattFill prst="pct5"><a:fgClr><a:schemeClr val="phClr"/></a:fgClr></a:pattFill>`,
            )
            .replace('<a:lnStyleLst>', '<a:lnStyleLst><a:ln w="0"><a:noFill/></a:ln>')
            .replace(
                '<a:bgFillStyleLst>',
                `<a:bgFillStyleLst><a:blipFill>
                    <a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId7"/>
                 </a:blipFill>`,
            );
        const fmt = parseThemePart(themeWithStyles(styles)).themeElements.fmtScheme;
        expect(fmt.name).toBeUndefined();
        expect(fmt.fillStyleLst).toEqual([
            { type: 'grpFill' },
            { type: 'solidFill', color: undefined },
            {
                type: 'pattFill',
                prst: 'pct5',
                fgClr: { type: 'schemeClr', val: 'phClr', transforms: [] },
                bgClr: undefined,
            },
            { type: 'noFill' },
            { type: 'noFill' },
            { type: 'noFill' },
        ]);
        expect(fmt.lnStyleLst.map((line) => line.w)).toEqual([0, undefined, undefined, undefined]);
        expect(fmt.lnStyleLst[0]?.fill).toEqual({ type: 'noFill' });
        expect(fmt.bgFillStyleLst).toHaveLength(4);
        expect(fmt.bgFillStyleLst[0]).toMatchObject({
            type: 'blipFill',
            blipFill: { blip: { embed: 'rId7' } },
        });
    });

    it('按 Strict 百分比读取背景渐变和线条颜色变换', () => {
        const styles = MINIMAL_FMT_SCHEME.replace(
            '<a:bgFillStyleLst><a:noFill/>',
            `<a:bgFillStyleLst><a:gradFill><a:gsLst>
                <a:gs pos="0%"><a:schemeClr val="phClr"/></a:gs>
                <a:gs pos="87.5%"><a:srgbClr val="112233"/></a:gs>
            </a:gsLst></a:gradFill>`,
        ).replace(
            '<a:ln/>',
            `<a:ln w="20116800"><a:solidFill><a:schemeClr val="phClr"><a:shade val="75%"/></a:schemeClr></a:solidFill></a:ln>`,
        );
        const fmt = parseThemePart(themeWithStyles(styles, true)).themeElements.fmtScheme;
        expect(fmt.bgFillStyleLst[0]).toMatchObject({
            type: 'gradFill',
            stops: [{ pos: 0 }, { pos: 87500 }],
        });
        expect(fmt.lnStyleLst[0]).toMatchObject({
            w: 20116800,
            fill: { color: { transforms: [{ type: 'shade', val: 75000 }] } },
        });
    });

    it.each([
        ['<a:noFill/>', '<a:solidFill><a:srgbClr val="xyz"/></a:solidFill>'],
        ['<a:ln/>', '<a:ln w="-1"/>'],
        ['<a:ln/>', '<a:ln w="20116801"/>'],
        ['<a:ln/>', '<a:ln cap="bad"/>'],
        ['<a:ln/>', '<a:ln><a:noFill/><a:solidFill/></a:ln>'],
        [
            '<a:ln/>',
            '<a:ln><a:solidFill><a:schemeClr val="phClr"><a:shade val="75000"/></a:schemeClr></a:solidFill></a:ln>',
        ],
        ['<a:bgFillStyleLst><a:noFill/>', '<a:bgFillStyleLst><a:gradFill><a:gsLst/></a:gradFill>'],
        ['<a:noFill/>', '<x:noFill/>'],
        ['<a:ln/>', '<a:solidFill/>'],
        ['<a:effectStyle><a:effectLst/></a:effectStyle>', ''],
        ['<a:bgFillStyleLst><a:noFill/>', '<a:bgFillStyleLst>'],
        ['<a:lnStyleLst>', '<a:fillStyleLst/> <a:lnStyleLst>'],
        ['<a:lnStyleLst><a:ln/><a:ln/><a:ln/></a:lnStyleLst>', ''],
    ])('拒绝非法样式并报告主题路径（%s → %s）', (from, to) => {
        const part = themeWithStyles(MINIMAL_FMT_SCHEME.replace(from, to), true);
        expect(() => parseThemePart(part)).toThrowError(
            expect.objectContaining({ code: 'INVALID_THEME', path: '/xl/theme/theme1.xml' }),
        );
    });
});

describe('主题效果样式', () => {
    const list = '<a:effectLst/>';
    const scene =
        '<a:scene3d><a:camera prst="orthographicFront" zoom="125%"/><a:lightRig rig="twoPt" dir="bl"/></a:scene3d>';
    const item = (body: string) => `<a:effectStyle>${body}</a:effectStyle>`;
    function parse(items: string, strict = false) {
        const ns = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        const fmt = MINIMAL_FMT_SCHEME.replace(
            /<a:effectStyleLst>.*?<\/a:effectStyleLst>/s,
            `<a:effectStyleLst>${items}</a:effectStyleLst>`,
        );
        const xml = `<a:theme xmlns:a="${ns}" xmlns:x="urn:other"><a:themeElements>
            <a:clrScheme name="Office">${makeColorSlots(strict)}</a:clrScheme>
            ${MINIMAL_FONT_SCHEME}${fmt}</a:themeElements></a:theme>`;
        return parseThemePart(makeThemePart(xml)).themeElements.fmtScheme.effectStyleLst;
    }
    it('Strict 保留列表、图与重复项的顺序，忽略外部命名空间', () => {
        const glow =
            '<a:effectLst><a:glow><a:schemeClr val="phClr"><a:alpha val="50%"/></a:schemeClr></a:glow></a:effectLst>';
        const first = item(`<x:effectDag/>${glow}`);
        const graph = item(`<a:effectDag name="A"/>${scene}<a:sp3d/>`);
        const empty = item(list);
        const values = parse(`${first}<x:effectStyle/>${graph}${empty}${first}`, true);
        expect(values.map((s) => s.type)).toEqual([
            'effectLst',
            'effectDag',
            'effectLst',
            'effectLst',
        ]);
        expect(values[0]).toMatchObject({
            effectLst: {
                glow: {
                    rad: undefined,
                    color: {
                        type: 'schemeClr',
                        val: 'phClr',
                        transforms: [{ type: 'alpha', val: 50000 }],
                    },
                },
            },
        });
        expect(values[1]?.scene3d?.camera.zoom).toBe(125000);
        expect(values[1]?.sp3d).toMatchObject({ prstMaterial: undefined, extLst: [] });
        expect(values[2]).toStrictEqual({
            scene3d: undefined,
            sp3d: undefined,
            type: 'effectLst',
            effectLst: {
                glow: undefined,
                blur: undefined,
                fillOverlay: undefined,
                innerShdw: undefined,
                prstShdw: undefined,
                reflection: undefined,
                outerShdw: undefined,
                softEdge: undefined,
            },
        });
        expect(values[3]).toEqual(values[0]);
    });
    it.each([
        '',
        '<x:effectStyle/>',
        '<a:effectLst/>',
        item(''),
        item('<x:effectLst/>'),
        item(list + list),
        item('<a:effectDag/><a:effectDag/>'),
        item(`<a:effectDag/>${list}`),
        item(`${list}<a:effectDag/>`),
        item(`<a:scene3d/>${list}`),
        item(`<a:sp3d/>${list}`),
        item(`${list}<a:scene3d/>`),
        item(`${list}${scene}${scene}`),
        item(`${list}<a:sp3d/><a:sp3d/>`),
        item(`${list}<a:sp3d prstMaterial="bad"/>`),
        item(`${list}<a:sp3d/><a:scene3d/>`),
        item(`${list}<a:other/>`),
        item('<a:effectLst><a:glow/></a:effectLst>'),
        item('<a:effectLst><a:softEdge rad="-1"/></a:effectLst>'),
        item(
            '<a:effectLst><a:outerShdw sx="100000"><a:srgbClr val="112233"/></a:outerShdw></a:effectLst>',
        ),
    ])('按主题路径报告缺失、非法或乱序的样式 %#', (third) => {
        expect(() => parse(item(list).repeat(2) + third, true)).toThrowError(
            expect.objectContaining({ code: 'INVALID_THEME', path: '/xl/theme/theme1.xml' }),
        );
    });
});

describe('主题根扩展 thm15:themeFamily', () => {
    const ns = 'http://schemas.microsoft.com/office/thememl/2012/main';
    const guid = '{05a4C25C-085E-4340-85a3-A5531E510DB2}';
    const id = '{2E142A2C-CD16-42D6-873A-C26D2A0506FA}';
    const vid = '{1BDDFF52-6CD6-40A5-AB3C-68EB2F1E4D0A}';
    const attrs = `name=" A " id=" ${id} " vid="${vid}"`;
    const family = `<f:themeFamily ${attrs}/>`;
    function theme(body: string, strict = false) {
        return `<a:theme xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}" xmlns:f="${ns}">
            <a:themeElements><a:clrScheme name="O">${makeColorSlots(strict)}</a:clrScheme>
            ${MINIMAL_FONT_SCHEME}${MINIMAL_FMT_SCHEME}</a:themeElements>
            <a:extLst>${body}</a:extLst></a:theme>`;
    }

    it('按 URI 与位置识别扩展，保留顺序、GUID 大小写和嵌套原文', () => {
        const nested = `<a:ext uri="${ns}"><f:future/></a:ext>`;
        const unknown = `<a:ext uri="${ns.toUpperCase()}"><f:themeFamily/></a:ext>`;
        const body = `${unknown}<a:ext uri=" ${guid} "><f:themeFamily ${attrs}>
            <f:extLst>${nested}</f:extLst></f:themeFamily></a:ext><a:ext uri="other"/>`;
        const part = parseThemePart(makeThemePart(theme(body)));
        expect(part.extLst.map((e) => e.type)).toEqual(['unknown', 'themeFamily', 'unknown']);
        const [first, second] = part.extLst;
        if (first?.type !== 'unknown' || second?.type !== 'themeFamily') expect.unreachable();
        expect(first.node.rawStr()).toBe(unknown);
        expect(second).toMatchObject({ uri: guid, name: ' A ', id, vid });
        expect(second.extLst[0]?.node.rawStr()).toBe(nested);
        expect(second.extLst[0]?.node.child('future', ns)).toBeDefined();
    });

    it('Strict 主题支持规范中的 URI 和显式空名称', () => {
        const body = `<a:ext uri="${ns}">${family.replace(' A ', '')}</a:ext>`;
        expect(parseThemePart(makeThemePart(theme(body, true))).extLst).toEqual([
            { type: 'themeFamily', uri: ns, name: '', id, vid, extLst: [] },
        ]);
    });

    it.each([
        '',
        family + family,
        family.replace('f:', 'a:'),
        family.replace('themeFamily', 'other'),
        family.replace('name=" A "', ''),
        family.replace(`id=" ${id} "`, ''),
        family.replace(`vid="${vid}"`, ''),
        family.replace(id, id.toLowerCase()),
        family.replace(vid, vid.slice(1, -1)),
        family.replace(vid, `\u00a0${vid}`),
        ...['<a:extLst/>', '<f:extLst/><f:extLst/>', '<f:extLst><a:ext/></f:extLst>'].map(
            (children) => `<f:themeFamily ${attrs}>${children}</f:themeFamily>`,
        ),
    ])('拒绝已识别扩展的非法结构与属性 %#', (xml) => {
        expectThemeError(theme(`<a:ext uri="${ns}">${xml}</a:ext>`));
    });
});

describe('主题对象默认定义', () => {
    function parse(content: string, strict = false) {
        return parseThemePart(
            makeThemePart(`<a:theme xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}" xmlns:x="urn:other">
 <a:themeElements><a:clrScheme name="Office">${makeColorSlots(strict)}</a:clrScheme>${MINIMAL_FONT_SCHEME}${MINIMAL_FMT_SCHEME}</a:themeElements>
 ${content}</a:theme>`),
        ).objectDefaults;
    }
    const required =
        '<a:spPr><a:noFill/></a:spPr><a:bodyPr rot="60000"/><a:lstStyle><a:lvl1pPr><a:defRPr b="1"/></a:lvl1pPr></a:lstStyle>';
    const line = `<a:lnDef>${required}</a:lnDef>`;
    it.each([false, true])(
        '区分省略与空容器，保留三种定义、样式引用和两层扩展（Strict=%s）',
        (strict) => {
            expect(parse('', strict)).toBeUndefined();
            expect(parse('<a:objectDefaults/>', strict)).toStrictEqual({
                spDef: undefined,
                lnDef: undefined,
                txDef: undefined,
                extLst: undefined,
            });
            const style =
                '<a:style><a:lnRef idx="2"/><a:fillRef idx="0"/><a:effectRef idx="1"/><a:fontRef idx="minor"/></a:style>';
            const ext = '<a:extLst><a:ext uri="urn:test"><x:item/></a:ext></a:extLst>';
            const defs = parse(
                `<a:objectDefaults><x:spDef/><a:spDef>${required + style + ext}</a:spDef>${line}<a:txDef>${required}<a:extLst/></a:txDef>${ext}</a:objectDefaults>`,
                strict,
            );
            expect(defs?.spDef).toMatchObject({
                spPr: { fill: { type: 'noFill' } },
                style: { lnRef: { idx: 2 }, fillRef: { idx: 0 }, fontRef: { idx: 'minor' } },
                extLst: [{ type: 'unknown', uri: 'urn:test', node: expect.anything() }],
            });
            expect(defs?.lnDef).toMatchObject({
                bodyPr: { rot: 60000 },
                style: undefined,
                extLst: undefined,
            });
            expect(defs?.txDef).toMatchObject({
                lstStyle: { lvl1pPr: { defRPr: { b: true } } },
                extLst: [],
            });
            expect(defs?.extLst).toMatchObject([{ uri: 'urn:test', type: 'unknown' }]);
        },
    );
    it.each([
        line + line,
        `${line}<a:spDef>${required}</a:spDef>`,
        `<a:extLst/>${line}`,
        '<a:other/>',
        '<a:lnDef/>',
        '<a:spDef><a:spPr/><a:lstStyle/></a:spDef>',
        '<a:txDef><a:spPr/><a:bodyPr/></a:txDef>',
        `<a:lnDef>${required}<a:bodyPr/></a:lnDef>`,
        `<a:lnDef>${required}<a:style/></a:lnDef>`,
        line.replace('60000', 'bad'),
        '<a:extLst><a:ext/></a:extLst>',
    ])('拒绝乱序、重复、缺项和非法嵌套值 %#', (content) => {
        expect(() => parse(`<a:objectDefaults>${content}</a:objectDefaults>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_THEME', path: '/xl/theme/theme1.xml' }),
        );
    });
});

describe('主题覆盖部件', () => {
    const wrap = (body: string, ns: string = DRAWINGML_MAIN_NS) =>
        `<a:themeOverride xmlns:a="${ns}" xmlns:x="urn:test">${body}</a:themeOverride>`;
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])('空覆盖、单项和完整方案 %s', (ns) => {
        const color = `<a:clrScheme name="Custom">${makeColorSlots(ns === DRAWINGML_MAIN_STRICT_NS)}</a:clrScheme>`;
        const raw = makeThemePart(wrap('<x:clrScheme/>', ns));
        const empty = parseThemeOverridePart(raw);
        expect(empty.rawPart).toBe(raw);
        expect(empty.path).toBe(raw.path);
        expect(empty.xmlDocument()).toBe(empty.xmlDocument());
        expect(empty).toMatchObject({
            clrScheme: undefined,
            fontScheme: undefined,
            fmtScheme: undefined,
            diagnostics: [],
        });
        for (const mask of [1, 2, 3, 4, 5, 6, 7]) {
            const body = [color, MINIMAL_FONT_SCHEME, MINIMAL_FMT_SCHEME]
                .filter((_, i) => mask & (1 << i))
                .join('');
            const part = parseThemeOverridePart(makeThemePart(wrap(body, ns)));
            expect(part.clrScheme?.accent1.type).toBe(mask & 1 ? 'hslClr' : undefined);
            expect(part.fontScheme?.majorFont.latin.typeface).toBe(
                mask & 2 ? 'Aptos Display' : undefined,
            );
            expect(part.fmtScheme?.fillStyleLst.length).toBe(mask & 4 ? 3 : undefined);
        }
    });
    it.each([
        wrap('<a:extLst/>'),
        wrap('<a:clrScheme name="bad"/>'),
        wrap(MINIMAL_FONT_SCHEME.repeat(2)),
        wrap(MINIMAL_FMT_SCHEME + MINIMAL_FONT_SCHEME),
        wrap('', 'urn:wrong'),
        `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"/>`,
    ])('拒绝错误根、重复、乱序或不完整方案 %#', (xml) => {
        const raw = makeThemePart(xml);
        expect(() => parseThemeOverridePart(raw)).toThrowError(
            expect.objectContaining({ code: 'INVALID_THEME', path: raw.path }),
        );
    });
    it('保留 XML 错误链', () => {
        const raw = makeThemePart(wrap('').replace('</a:themeOverride>', ''));
        expect(() => parseThemeOverridePart(raw)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_THEME',
                path: raw.path,
                cause: expect.any(Error),
            }),
        );
    });
});
