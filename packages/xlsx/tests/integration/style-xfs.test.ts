import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

function load(name: string) {
    const path = new URL(`../fixtures/${name}.xlsx`, import.meta.url);
    const wb = openWorkbook(readFileSync(path));
    const ws = wb.worksheet('Style');
    const styles = wb.parts.styles();
    const probe = styles?.cellStyles.find((s) => s.name === 'Probe');
    if (!ws || !styles || !probe) throw new Error(name);
    const parent = styles.cellStyleXfs[probe.xfId];
    if (!parent) throw new Error(name);
    return { wb, ws, probe, parent };
}

describe('命名样式与单元格 XF', () => {
    it('同一命名样式允许单元格分别覆盖字体和数字格式', () => {
        const { wb, ws, probe, parent } = load('excel-native/styles/named-style-local-overrides');
        expect(wb.namedStyles().map((s) => s.name)).toEqual(['Probe', '常规']);
        expect(wb.namedStyle('Normal')).toBeUndefined();
        expect(wb.normalStyle()).toBe(wb.namedStyle('常规'));
        const named = wb.namedStyle('probe');
        expect(named?.partModel).toBe(probe);
        expect(named?.xf).toBe(parent);
        expect(named?.font?.bold).toBe(true);
        expect(named?.numFmt?.id).toBe(2);
        expect(ws.cell('C1').style()?.namedStyle).toBe(named);
        expect(probe.builtinId).toBeUndefined();
        expect(parent).toMatchObject({ fontId: 1, numFmtId: 2, fillId: 2 });
        for (const ref of ['A1', 'B1', 'C1']) {
            expect(ws.cell(ref).style()?.partModel.xfId).toBe(probe.xfId);
        }
        expect(ws.cell('A1').style()?.partModel.applyFont).toBeUndefined();
        expect(ws.cell('B1').style()).toMatchObject({
            font: { bold: true, italic: true },
            partModel: { applyFont: true },
        });
        expect(ws.cell('C1').style()).toMatchObject({
            numFmt: { id: 9 },
            partModel: { applyNumberFormat: true },
        });
    });

    it('修改命名样式后，局部斜体保留原字体颜色，百分比保留数字格式', () => {
        const { ws } = load('excel-native/styles/named-style-edited');
        for (const ref of ['A1', 'B1', 'C1']) {
            const style = ws.cell(ref).style();
            expect(style?.alignment?.horizontal).toBe('right');
            expect(style?.fill?.fgColor?.rgb).toBe('C6EFCE');
            expect(style?.font?.color?.partModel.rgb).toBe(ref === 'B1' ? undefined : 'FF0066CC');
        }
        expect(ws.cell('B1').style()?.font).toMatchObject({
            italic: true,
            color: { partModel: { theme: 1 } },
        });
        expect(ws.cell('B1').style()?.numFmt.formatCode).toBe('0.000');
        expect(ws.cell('C1').style()?.numFmt.id).toBe(9);
    });

    it('单元格 XF 的 apply 标记不代替组件引用，重存可改写标记', () => {
        const input = load('synthetic/styles/apply-flags-conflict');
        const saved = load('excel-resaved/styles/apply-flags-conflict');
        expect(
            [1, 2, 3, 4, 5].map((r) => input.ws.cell(r, 2).style()?.partModel.applyFont),
        ).toEqual([undefined, false, true, true, false]);
        for (const { ws } of [input, saved]) {
            for (let row = 1; row <= 5; row++) {
                expect(ws.cell(row, 1).style()?.font?.bold).toBe(true);
                for (const col of [2, 3]) {
                    const style = ws.cell(row, col).style();
                    expect(style?.font?.bold ?? false).toBe(false);
                    expect(style?.fill?.patternType).toBe('none');
                    expect(style?.border?.bottom?.style).toBeUndefined();
                    expect(style?.numFmt.id).toBe(0);
                    expect(style?.alignment?.horizontal).not.toBe('center');
                    expect(style?.protection?.locked ?? true).toBe(true);
                }
                expect(ws.cell(row, 4).style()).toMatchObject({
                    font: { italic: true },
                    numFmt: { id: 9 },
                });
            }
        }
        expect(saved.ws.cell('B2').style()?.partModel).toMatchObject({
            applyFont: true,
            applyFill: true,
            applyBorder: true,
            applyNumberFormat: true,
            applyAlignment: true,
            applyProtection: true,
        });
        expect(saved.ws.cell('A3').style()?.partModel.applyFont).toBeUndefined();
        expect(saved.ws.cell('D2').style()?.partModel.applyFill).toBeUndefined();
    });

    it('标记与实际组件差异不一致时，Excel 更新后保留局部差异', () => {
        const { ws } = load('excel-resaved/styles/apply-flags-conflict-style-edited');
        const same = ws.cell('A3').style();
        expect(same?.font?.color?.partModel.rgb).toBe('FF0066CC');
        expect(same?.numFmt.formatCode).toBe('0.000');
        const different = ws.cell('B2').style();
        expect(different?.font?.color?.partModel.theme).toBe(1);
        expect(different?.alignment?.horizontal).toBe('left');
        expect(different?.numFmt.id).toBe(0);
        const mixed = ws.cell('D2').style();
        expect(mixed?.font?.italic).toBe(true);
        expect(mixed?.numFmt.id).toBe(9);
        expect(mixed?.alignment?.horizontal).toBe('right');
    });

    it('命名样式仅应用已启用的组件，未启用的数字格式沿用目标值', () => {
        const { wb, ws, parent } = load('excel-resaved/styles/named-style-selected-components');
        const named = wb.namedStyle('Probe');
        expect(named?.xf.applyFill).toBe(false);
        expect(named?.fill?.fgColor?.rgb).toBe('FFE699');
        expect(parent).toMatchObject({
            applyFill: false,
            applyNumberFormat: false,
            applyProtection: false,
        });
        const style = ws.cell('G1').style();
        expect(style?.font?.bold).toBe(true);
        expect(style?.border?.bottom?.style).toBe('medium');
        expect(style?.alignment?.horizontal).toBe('center');
        expect(style?.numFmt.id).toBe(0);
        expect(style?.fill?.patternType).toBe('none');
        expect(style?.protection?.locked).toBeUndefined();
        expect(ws.cell('D1').style()?.numFmt.id).toBe(9);
    });

    it('修改常规样式后，显式引用字体 0 的其他命名样式单元格也可变色', () => {
        const { wb, ws, probe } = load('excel-resaved/styles/apply-flags-conflict-normal-edited');
        const styles = wb.parts.styles();
        const defaultXf = styles?.cellXfs[0];
        expect(styles?.numFmts.find((f) => f.numFmtId === defaultXf?.numFmtId)?.formatCode).toBe(
            '0.000',
        );
        const local = ws.cell('B1').style();
        expect(local?.partModel.xfId).toBe(probe.xfId);
        expect(local?.partModel.fontId).toBe(0);
        expect(local?.font?.partModel).toBe(styles?.fonts[0]);
        expect(local?.font?.color?.partModel.rgb).toBe('FF0066CC');
        expect(local?.numFmt.id).toBe(0);
    });
});

describe('命名样式的生命周期', () => {
    it('删除 Probe 回到 Normal，保留局部字体组和数字格式', () => {
        const wb = openWorkbook(
            readFileSync(
                new URL(
                    '../fixtures/excel-native/styles/named-style-deleted.xlsx',
                    import.meta.url,
                ),
            ),
        );
        const ws = wb.worksheet('Style');
        const styles = wb.parts.styles();
        expect(styles?.cellStyles.map((s) => s.builtinId)).toEqual([0]);
        for (const ref of ['A1', 'B1', 'C1']) {
            expect(ws?.cell(ref).style()?.partModel).toMatchObject({ xfId: 0, fillId: 0 });
        }
        expect(ws?.cell('A1').style()?.partModel.fontId).toBe(0);
        expect(ws?.cell('B1').style()?.font).toMatchObject({ bold: true, italic: true });
        expect(ws?.cell('C1').style()?.numFmt.id).toBe(9);
    });
    it('重新应用 Probe 清除局部斜体和百分比', () => {
        const { ws, probe } = load('excel-native/styles/named-style-reapplied');
        const a = ws.cell('A1').style();
        expect(a?.partModel.xfId).toBe(probe.xfId);
        expect(a?.font?.italic).toBeUndefined();
        expect(a?.numFmt.id).toBe(2);
        expect(ws.cell('B1').style()).toBe(a);
        expect(ws.cell('C1').style()).toBe(a);
    });
    it('共享 XF 的两个名称保留独立声明，修改 Twin 后 C1 仍为百分比', () => {
        for (const name of [
            'synthetic/styles/shared-style-xf',
            'excel-resaved/styles/shared-style-xf-edited',
        ]) {
            const { wb, ws, probe } = load(name);
            const names = wb.parts
                .styles()
                ?.cellStyles.filter((s) => s.xfId === probe.xfId)
                .map((s) => s.name);
            expect(names?.sort()).toEqual(['Probe', 'Twin']);
            expect(wb.namedStyle('Twin')).not.toBe(wb.namedStyle('Probe'));
            expect(wb.namedStyle('Twin')?.xf).toBe(wb.namedStyle('Probe')?.xf);
            expect(() => ws.cell('A1').style()?.namedStyle).toThrow(/xfId=1/);
            expect(() => ws.cell('B1').declaredStyle()?.namedStyle).toThrow(/xfId=1/);
            for (const ref of ['A1', 'B1']) {
                const style = ws.cell(ref).style();
                expect(style?.partModel.xfId).toBe(probe.xfId);
                if (name.startsWith('synthetic/')) expect(style?.numFmt.id).toBe(2);
                else expect(style?.numFmt.formatCode).toBe('0.0000');
            }
            expect(ws.cell('C1').style()?.numFmt.id).toBe(9);
        }
    });
});

describe('Normal 位于非零索引时的单元格 XF', () => {
    it('原件区分省略、显式 0 和显式引用 Normal', () => {
        const { ws, wb, probe } = load('synthetic/styles/normal-nonzero-xf');
        const normal = wb.parts.styles()?.cellStyles.find((s) => s.builtinId === 0);
        expect(probe.xfId).toBe(0);
        expect(normal?.xfId).toBe(1);
        const named = wb.namedStyle('Probe');
        expect(named?.partModel).toBe(probe);
        expect(wb.normalStyle()?.partModel).toBe(normal);
        expect(ws.cell('A1').declaredStyle()?.namedStyle).toBeUndefined();
        expect(ws.cell('A1').style()?.namedStyle).toBe(named);
        expect(ws.cell('B1').declaredStyle()?.namedStyle).toBe(named);
        expect(ws.cell('C1').style()?.namedStyle).toBe(wb.normalStyle());
        expect(wb.defaultStyle()?.namedStyle).toBe(wb.normalStyle());
        const cells = ['A1', 'B1', 'C1'].map((ref) => ws.cell(ref).declaredStyle());
        expect(cells.map((s) => s?.partModel.xfId)).toEqual([undefined, 0, 1]);
        expect(cells.map((s) => s?.partModel.numFmtId)).toEqual([9, 9, 9]);
        expect(ws.cell('D1').style()?.partModel.xfId).toBe(1);
    });
    it('Excel 重存时将 Normal 排回 0，A1 和 B1 均引用 Probe', () => {
        const { ws, wb, probe } = load('excel-resaved/styles/normal-nonzero-xf');
        expect(probe.xfId).toBe(1);
        expect(wb.parts.styles()?.cellStyles.find((s) => s.builtinId === 0)?.xfId).toBe(0);
        expect(['A1', 'B1', 'C1'].map((ref) => ws.cell(ref).style()?.partModel.xfId)).toEqual([
            1, 1, 0,
        ]);
        expect(ws.cell('A1').style()?.numFmt.id).toBe(9);
        expect(ws.cell('A1').style()?.namedStyle?.name).toBe('Probe');
        expect(ws.cell('C1').style()?.namedStyle?.builtinId).toBe(0);
    });
    it('默认格式改为与 C1 相同后，Excel 重存时省略 A1 和 B1 的样式索引', () => {
        const { ws, probe } = load('excel-resaved/styles/normal-nonzero-xf-matching-default');
        expect(probe.xfId).toBe(1);
        for (const ref of ['A1', 'B1']) {
            expect(ws.cell(ref).exists).toBe(true);
            expect(ws.cell(ref).declaredStyle()).toBeUndefined();
            expect(ws.cell(ref).style()).toMatchObject({
                index: 0,
                numFmt: { id: 9 },
                partModel: { xfId: 0 },
            });
        }
    });
});

describe('Excel 命名样式声明', () => {
    it('同名重建后样式索引未变，标识已变', () => {
        const before = load('excel-native/styles/named-style-local-overrides').probe;
        const { wb, probe } = load('excel-native/styles/named-style-recreated');
        expect(probe.xfId).toBe(before.xfId);
        expect(before.uid).toBe('{67521E75-2041-BE45-BBEE-E33ADD7478FB}');
        expect(probe.uid).toBe('{CE264D3C-655A-5E45-8553-458E7678BAD7}');
        expect(wb.namedStyle('Probe')?.partModel).toBe(probe);
        expect(wb.normalStyle()?.partModel.uid).toBeUndefined();
    });
    it('重存后的未知扩展只归属于声明它的命名样式', () => {
        const { wb, probe } = load('excel-resaved/styles/named-style-extension');
        expect(probe.extLst).toMatchObject([{ type: 'unknown', uri: 'urn:fixture:style' }]);
        expect(probe.extLst[0]?.node.child('flag', 'urn:fixture:style')?.attr('v')).toBe('1');
        expect(wb.normalStyle()?.partModel.extLst).toEqual([]);
    });
    it('无效标识在首次加载样式表时报告，不阻止打开工作簿', () => {
        const url = new URL(
            '../fixtures/excel-native/styles/named-style-local-overrides.xlsx',
            import.meta.url,
        );
        const files = unzipSync(readFileSync(url));
        const key = 'xl/styles.xml';
        const xml = strFromU8(files[key] ?? new Uint8Array());
        files[key] = strToU8(xml.replace(/xr:uid="[^"]+"/, 'xr:uid="bad"'));
        const wb = openWorkbook(zipSync(files));
        const error = expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/styles.xml' });
        expect(() => wb.namedStyle('Probe')).toThrowError(error);
        expect(() => wb.parts.styles()).toThrowError(error);
    });
});
