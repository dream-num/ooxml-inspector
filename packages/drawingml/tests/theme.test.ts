import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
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
        // Invalid pitchFamily
        expectThemeError(
            `<a:theme xmlns:a="${DRAWINGML_MAIN_NS}"><a:themeElements><a:clrScheme name="O">${makeColorSlots(false)}</a:clrScheme>${MINIMAL_FONT_SCHEME.replace('pitchFamily="34"', 'pitchFamily="99"')}${MINIMAL_FMT_SCHEME}</a:themeElements></a:theme>`,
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
        expect(parsed.extLst[0]?.type).toBe('unknown');
        expect(parsed.extLst[0]?.uri).toBe('{1234}');
        expect(parsed.extLst[0]?.node.child('flag', 'urn:example:x14')?.attr('v')).toBe('1');
        expect(parsed.extLst[0]?.node.rawStr()).toBe(
            '<a:ext uri="{1234}"><x14:flag v="1"/></a:ext>',
        );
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
