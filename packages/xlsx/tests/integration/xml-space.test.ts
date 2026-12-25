import { readFileSync } from 'node:fs';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { SPREADSHEET_NS } from '../../src/common/namespace.js';
import { openWorkbook, richTextToPlainText } from '../../src/index.js';

function workbook(sst: string, worksheet: string) {
    const parts = unzipSync(
        readFileSync(
            new URL('../fixtures/excel-native/worksheet/shared-strings.xlsx', import.meta.url),
        ),
    );
    parts['xl/sharedStrings.xml'] = strToU8(sst);
    parts['xl/worksheets/sheet1.xml'] = strToU8(worksheet);
    return openWorkbook(zipSync(parts));
}

it('共享字符串、内联文本和公式字符串缓存按元素裁剪，保留原始声明', () => {
    const wb = workbook(
        `<sst xmlns="${SPREADSHEET_NS}">
            <si><t>  plain  </t></si>
            <si><t xml:space="preserve">  preserved  </t></si>
            <si><r><t>  r1  </t></r><r><t>  r2  </t></r></si>
            <si><r><t xml:space="preserve">  r1  </t></r><r><t>  r2  </t></r></si>
        </sst>`,
        `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1">
            <c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>
            <c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c>
            <c r="E1" t="inlineStr"><is><t>  inline_plain  </t></is></c>
            <c r="F1" t="inlineStr"><is><t xml:space="preserve">  inline_preserved  </t></is></c>
            <c r="G1" t="str"><f>"  v_plain  "</f><v>  v_plain  </v></c>
            <c r="H1" t="str"><v xml:space="preserve">  v_preserved  </v></c>
        </row></sheetData></worksheet>`,
    );
    const ws = wb.worksheetAt(0);
    if (!ws) throw new Error('缺少工作表');
    const shared = ['plain', '  preserved  ', 'r1r2', '  r1  r2'];
    expect(wb.sharedStrings()).toEqual(shared);
    expect(ws.range('A1:H1').values()).toEqual([
        [...shared, 'inline_plain', '  inline_preserved  ', 'v_plain', '  v_preserved  '],
    ]);
    expect(ws.cell('A1').richText?.t).toBe('  plain  ');
    expect(ws.cell('A1').richText?.preserveSpace).toBeUndefined();
    const mixed = ws.cell('D1').richText;
    if (!mixed) throw new Error('缺少富文本');
    expect(mixed).toBe(wb.parts.sharedStrings()?.si[3]);
    expect(richTextToPlainText(mixed)).toBe('  r1    r2  ');
    expect(mixed.r[0]?.preserveSpace).toBe(true);
    expect(mixed.r[1]?.preserveSpace).toBeUndefined();
    expect(ws.cell('E1').partModel?.is?.t).toBe('  inline_plain  ');
    expect(ws.cell('G1').partModel?.v).toBe('  v_plain  ');
    expect(ws.cell('G1').partModel?.vPreserveSpace).toBeUndefined();
    expect(ws.cell('H1').partModel?.vPreserveSpace).toBe(true);
});

it('继承共享字符串表和工作表上的 preserve，default 仅覆盖当前子树', () => {
    const wb = workbook(
        `<sst xmlns="${SPREADSHEET_NS}" xml:space="preserve">
            <si><t>  inherited  </t></si>
            <si><t xml:space="default">  explicit_default  </t></si>
        </sst>`,
        `<worksheet xmlns="${SPREADSHEET_NS}" xml:space="preserve"><sheetData><row r="1">
            <c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>
            <c r="C1" t="inlineStr"><is><r xml:space="default"><t> a </t></r><r><t> b </t></r></is></c>
            <c r="D1" t="str" xml:space="default"><v> c </v></c>
            <c r="E1" t="str"><v> d </v></c>
        </row></sheetData></worksheet>`,
    );
    expect(wb.sharedStrings()).toEqual(['  inherited  ', 'explicit_default']);
    expect(wb.worksheetAt(0)?.range('A1:E1').values()).toEqual([
        ['  inherited  ', 'explicit_default', 'a b ', 'c', ' d '],
    ]);
});
