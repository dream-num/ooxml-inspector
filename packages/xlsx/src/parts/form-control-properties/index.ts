import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';

import { X14, isSpreadsheetNs } from '../../common/namespace.js';
import { type XmlPartModel, createLazyXmlDocument } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';

/**
 * 表单控件属性（[MS-XLSX] §2.1.1、§2.6.65）。不补控件默认值，不解析公式引用。
 * @public
 */
export interface FormControlPropertiesPart extends XmlPartModel {
    readonly objectType:
        | 'Button'
        | 'CheckBox'
        | 'Drop'
        | 'GBox'
        | 'Label'
        | 'List'
        | 'Radio'
        | 'Scroll'
        | 'Spin'
        | 'EditBox'
        | 'Dialog'
        | undefined;
    readonly checked: 'Unchecked' | 'Checked' | 'Mixed' | undefined;
    readonly colored: boolean | undefined;
    readonly dropLines: number | undefined;
    readonly dropStyle: 'combo' | 'comboedit' | 'simple' | undefined;
    readonly dx: number | undefined;
    readonly firstButton: boolean | undefined;
    readonly fmlaGroup: string | undefined;
    readonly fmlaLink: string | undefined;
    readonly fmlaRange: string | undefined;
    readonly fmlaTxbx: string | undefined;
    readonly horiz: boolean | undefined;
    readonly inc: number | undefined;
    readonly justLastX: boolean | undefined;
    readonly lockText: boolean | undefined;
    readonly max: number | undefined;
    readonly min: number | undefined;
    /** 从 1 开始的索引列表原文，空串和省略分开保留。 */
    readonly multiSel: string | undefined;
    readonly noThreeD: boolean | undefined;
    readonly noThreeD2: boolean | undefined;
    readonly page: number | undefined;
    readonly sel: number | undefined;
    readonly seltype: 'single' | 'multi' | 'extended' | undefined;
    readonly textHAlign: 'left' | 'center' | 'right' | 'justify' | 'distributed' | undefined;
    readonly textVAlign: 'top' | 'center' | 'bottom' | 'justify' | 'distributed' | undefined;
    readonly val: number | undefined;
    readonly widthMin: number | undefined;
    readonly editVal: 'text' | 'integer' | 'number' | 'reference' | 'formula' | undefined;
    readonly multiLine: boolean | undefined;
    readonly verticalBar: boolean | undefined;
    readonly passwordEdit: boolean | undefined;
    readonly itemLst:
        | {
              readonly items: readonly { readonly val: string }[];
              readonly extLst: readonly UnknownExtension[];
          }
        | undefined;
    readonly extLst: readonly UnknownExtension[];
}

const code = 'INVALID_FORM_CONTROL_PROPERTIES';

function invalid(path: string, reason: string) {
    return new XlsxError(code, `${reason} in ${path}`, { path });
}

function readAttributes(tag: XmlStartTag, path: string) {
    function attr<T>(name: string, parse: (value: string) => T | undefined) {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const value = parse(raw);
        if (value === undefined) throw invalid(path, `Invalid ${name} on x14:formControlPr`);
        return value;
    }
    function token<const T extends string>(name: string, ...values: T[]) {
        return attr(name, (raw) => {
            const text = trimXmlWs(raw);
            return values.find((v) => v === text);
        });
    }
    function alignment<const T extends string>(name: string, ...values: T[]) {
        // 对齐方式是 xsd:string，其他枚举是 xsd:token。
        return attr(name, (raw) => values.find((v) => v === raw));
    }
    const bool = (name: string) =>
        attr(name, (raw) => {
            const text = trimXmlWs(raw);
            return text === text.trim() ? parseXmlBoolean(text) : undefined;
        });
    const uint = (name: string, max = 0xffffffff) =>
        attr(name, (raw) => {
            const text = trimXmlWs(raw);
            const n = text === text.trim() ? parseUnsignedInt(text) : undefined;
            return n !== undefined && n <= max ? n : undefined;
        });
    const objectType = token(
        'objectType',
        'Button',
        'CheckBox',
        'Drop',
        'GBox',
        'Label',
        'List',
        'Radio',
        'Scroll',
        'Spin',
        'EditBox',
        'Dialog',
    );
    const seltype = token('seltype', 'single', 'multi', 'extended');
    const multiSel = tag.attr('multiSel');
    if (multiSel !== undefined) {
        // Excel 在 extended 模式也会写出 multiSel，并可用空串表示空列表。
        if (
            (objectType !== undefined && objectType !== 'List') ||
            (seltype !== 'multi' && seltype !== 'extended')
        )
            throw invalid(path, 'Unexpected multiSel on x14:formControlPr');
        if (
            multiSel !== '' &&
            multiSel.split(',').some((v) => !/^0*[1-9][0-9]*$/.test(trimXmlWs(v)))
        )
            throw invalid(path, 'Invalid multiSel on x14:formControlPr');
    }
    return {
        objectType,
        checked: token('checked', 'Unchecked', 'Checked', 'Mixed'),
        colored: bool('colored'),
        dropLines: uint('dropLines', 30000),
        dropStyle: token('dropStyle', 'combo', 'comboedit', 'simple'),
        dx: uint('dx'),
        firstButton: bool('firstButton'),
        fmlaGroup: attr('fmlaGroup', decodeXstring),
        fmlaLink: attr('fmlaLink', decodeXstring),
        fmlaRange: attr('fmlaRange', decodeXstring),
        fmlaTxbx: attr('fmlaTxbx', decodeXstring),
        horiz: bool('horiz'),
        inc: uint('inc', 30000),
        justLastX: bool('justLastX'),
        lockText: bool('lockText'),
        max: uint('max', 30000),
        min: uint('min', 30000),
        multiSel,
        noThreeD: bool('noThreeD'),
        noThreeD2: bool('noThreeD2'),
        page: uint('page', 30000),
        sel: uint('sel'),
        seltype,
        textHAlign: alignment('textHAlign', 'left', 'center', 'right', 'justify', 'distributed'),
        textVAlign: alignment('textVAlign', 'top', 'center', 'bottom', 'justify', 'distributed'),
        val: uint('val'),
        widthMin: uint('widthMin'),
        editVal: token('editVal', 'text', 'integer', 'number', 'reference', 'formula'),
        multiLine: bool('multiLine'),
        verticalBar: bool('verticalBar'),
        passwordEdit: bool('passwordEdit'),
    };
}

function readItems(r: XmlReader, path: string) {
    const items: { val: string }[] = [];
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (child.namespace !== X14 || extLst)
            throw invalid(path, `Unexpected <${child.name}> in x14:itemLst`);
        if (child.name === 'extLst') {
            extLst = readExtLst(r, isSpreadsheetNs, code, path);
            return;
        }
        if (child.name !== 'item') throw invalid(path, 'Expected x14:item');
        const val = child.attr('val');
        if (val === undefined) throw invalid(path, 'Missing val on x14:item');
        r.readChildren(() => {
            throw invalid(path, 'Unexpected child in x14:item');
        });
        items.push({ val });
    });
    return { items, extLst: extLst ?? [] };
}

export function parseFormControlPropertiesPart(part: Part): FormControlPropertiesPart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.namespace !== X14 || root.name !== 'formControlPr')
            throw invalid(path, 'Expected x14:formControlPr');
        const attrs = readAttributes(root, path);
        let itemLst: FormControlPropertiesPart['itemLst'];
        let extLst: readonly UnknownExtension[] | undefined;
        r.readChildren((child) => {
            if (child.namespace !== X14 || extLst)
                throw invalid(path, `Unexpected <${child.name}> in x14:formControlPr`);
            if (child.name === 'itemLst' && !itemLst) {
                if (
                    attrs.objectType !== undefined &&
                    attrs.objectType !== 'List' &&
                    attrs.objectType !== 'Drop'
                )
                    throw invalid(path, 'Unexpected x14:itemLst for this control type');
                itemLst = readItems(r, path);
            } else if (child.name === 'extLst') {
                extLst = readExtLst(r, isSpreadsheetNs, code, path);
            } else throw invalid(path, `Unexpected <${child.name}> in x14:formControlPr`);
        });
        return {
            path,
            rawPart: part,
            xmlDocument: createLazyXmlDocument(bytes),
            ...attrs,
            itemLst,
            extLst: extLst ?? [],
        };
    });
}
