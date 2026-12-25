import { readFileSync } from 'node:fs';
import { XmlDocument } from '@ooxml-inspector/xml';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it, vi } from 'vitest';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../../src/common/namespace.js';
import { type ThemeOverridePart, openWorkbook } from '../../src/index.js';

const target = 'xl/theme/themeOverride1.xml';
const rel = (ns: string, path = '../theme/themeOverride1.xml') =>
    `<Relationship Id="override" Type="${ns}/themeOverride" Target="${path}"/>`;

function withOverride(name: string, ns: string) {
    const files = unzipSync(
        readFileSync(new URL(`../fixtures/excel-native/drawing/${name}.xlsx`, import.meta.url)),
    );
    const types = files['[Content_Types].xml'];
    const theme = files['xl/theme/theme1.xml'];
    if (!types || !theme) expect.fail('缺少内容类型或工作簿主题');
    const scheme = XmlDocument.parseBytes(theme).root.child('themeElements')?.child('clrScheme');
    const accent = scheme?.child('accent1');
    if (!scheme || !accent) expect.fail('缺少工作簿配色方案或强调色');
    const colors = scheme
        .rawStr()
        .replace(accent.rawStr(), '<a:accent1><a:srgbClr val="1CADE4"/></a:accent1>');
    files[target] = strToU8(
        `<a:themeOverride xmlns:a="${scheme.namespace}">${colors}</a:themeOverride>`,
    );
    files['[Content_Types].xml'] = strToU8(
        strFromU8(types).replace(
            '</Types>',
            `<Override PartName="/${target}" ContentType="application/vnd.openxmlformats-officedocument.themeOverride+xml"/></Types>`,
        ),
    );
    files['xl/charts/_rels/chart1.xml.rels'] = strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel(ns)}</Relationships>`,
    );
    return files;
}

it.each([OFFICE_REL_NS, OFFICE_REL_STRICT_NS])(
    '沿普通图表的 %s 关系读取主题覆盖，工作簿主题保持原值',
    (ns) => {
        const wb = openWorkbook(zipSync(withOverride('charts', ns)));
        const [chart, control] = wb.worksheetAt(0)?.parts.charts() ?? [];
        if (!chart || !control) expect.fail('缺少图表或对照图表');
        const theme = wb.parts.theme();
        const override: ThemeOverridePart | undefined = wb.parts.chartThemeOverride(chart);
        expect(override).toMatchObject({
            path: `/${target}`,
            clrScheme: { name: 'Office', accent1: { type: 'srgbClr', val: '1CADE4' } },
            fontScheme: undefined,
            fmtScheme: undefined,
        });
        expect(wb.parts.chartThemeOverride(control)).toBeUndefined();
        expect(wb.parts.theme()).toBe(theme);
        expect(theme?.themeElements.clrScheme.accent1).toMatchObject({
            type: 'srgbClr',
            val: '156082',
        });
    },
);

it('普通图表和 ChartEx 按规范化路径复用主题覆盖，独立于颜色映射、样式、配色和工作簿主题', () => {
    const files = withOverride('chartex-mixed', OFFICE_REL_NS);
    const relPath = 'xl/charts/_rels/chartEx1.xml.rels';
    const rels = files[relPath];
    const xml = files['xl/charts/chart1.xml'];
    if (!rels || !xml) expect.fail('缺少 ChartEx 关系或普通图表');
    files[relPath] = strToU8(
        strFromU8(rels).replace(
            '</Relationships>',
            `${rel(OFFICE_REL_STRICT_NS, `/${target}`)}</Relationships>`,
        ),
    );
    const map =
        '<c:clrMapOvr bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent2" accent2="accent1" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
    files['xl/charts/chart1.xml'] = strToU8(strFromU8(xml).replace('<c:chart>', `${map}<c:chart>`));
    files['xl/theme/theme1.xml'] = strToU8('<bad/>');
    const wb = openWorkbook(zipSync(files));
    const parts = wb.worksheetAt(0)?.parts;
    const chart = parts?.charts()[0];
    const extended = parts?.chartExs()[0];
    if (!chart || !extended) expect.fail('缺少普通图表或 ChartEx');
    const style = wb.rawPackage.part('/xl/charts/style1.xml');
    const colors = wb.rawPackage.part('/xl/charts/colors1.xml');
    if (!style || !colors) expect.fail('缺少图表样式或配色');
    const styleReads = vi.spyOn(style, 'bytes');
    const colorReads = vi.spyOn(colors, 'bytes');
    const override = wb.parts.chartThemeOverride(extended);
    expect(override?.clrScheme?.accent1).toMatchObject({ val: '1CADE4' });
    expect(wb.parts.chartThemeOverride(chart)).toBe(override);
    expect(chart.clrMapOvr?.accent1).toBe('accent2');
    expect(styleReads).not.toHaveBeenCalled();
    expect(colorReads).not.toHaveBeenCalled();
    expect(wb.parts.chartStyle(extended)?.id).toBe(366);
    expect(wb.parts.chartColorStyle(extended)?.id).toBe(10);
    expect(() => wb.parts.theme()).toThrowError(expect.objectContaining({ code: 'INVALID_THEME' }));
    expect(() => wb.parts.chartThemeOverride({ ...extended })).toThrowError(
        expect.objectContaining({ code: 'INVALID_CHART', path: extended.path }),
    );
});
