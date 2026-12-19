import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import { XmlDocument } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { expect, vi } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
    PRESENTATION_STRICT_NS,
} from '../../src/common/namespace.js';
import type { XmlPartModel } from '../../src/common/part-base.js';

export const canvas =
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>';
export const slots =
    'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
export const requiredMaster = `${canvas}<p:clrMap ${slots}/>`;
export const mce =
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a"><p:transition/></mc:Choice></mc:AlternateContent>';
export const ext = '<p:extLst mod="1"><p:ext uri=" test "><a:x/></p:ext></p:extLst>';
export const contentTypes = strToU8(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
);
export function xml(root: string, body: string, attrs = '', strict = false) {
    return `<p:${root} xmlns:p="${strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS}" xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}" ${attrs}>${body}</p:${root}>`;
}
export function part(source: string) {
    const raw = openPackage(
        zipSync({ '[Content_Types].xml': contentTypes, 'test.xml': strToU8(source) }),
    ).part('/test.xml');
    if (!raw) expect.fail('缺少测试 Part');
    return raw;
}
export function snapshot<T extends XmlPartModel>(load: () => T, root: string) {
    const spy = vi.spyOn(XmlDocument, 'parseBytes');
    try {
        const model = load();
        model.rawPart.bytes().fill(0);
        expect(spy).not.toHaveBeenCalled();
        const doc = model.xmlDocument();
        expect(doc.root.name).toBe(root);
        expect(model.xmlDocument()).toBe(doc);
        expect(spy).toHaveBeenCalledTimes(1);
        return model;
    } finally {
        spy.mockRestore();
    }
}

// 每个位置分别构造重复与相邻逆序。
export function invalidSequences(children: string[]) {
    return children.flatMap((child, i) => {
        const duplicate = children.slice();
        duplicate.splice(i, 0, child);
        const swapped = children.slice();
        if (i === 0) return [duplicate.join('')];
        swapped.splice(i, 1);
        swapped.splice(i - 1, 0, child);
        return [duplicate.join(''), swapped.join('')];
    });
}

export function theme(strict: boolean) {
    const colors = 'dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'
        .split(' ')
        .map((k) => `<a:${k}><a:srgbClr val="000000"/></a:${k}>`)
        .join('');
    const font = '<a:latin typeface="A"/><a:ea typeface=""/><a:cs typeface=""/>';
    const styles = Object.entries({
        fillStyleLst: '<a:noFill/>',
        lnStyleLst: '<a:ln/>',
        effectStyleLst: '<a:effectStyle><a:effectLst/></a:effectStyle>',
        bgFillStyleLst: '<a:noFill/>',
    })
        .map(([k, v]) => `<a:${k}>${v.repeat(3)}</a:${k}>`)
        .join('');
    return `<a:theme xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}"><a:themeElements><a:clrScheme name="A">${colors}</a:clrScheme><a:fontScheme name="A"><a:majorFont>${font}</a:majorFont><a:minorFont>${font}</a:minorFont></a:fontScheme><a:fmtScheme name="A">${styles}</a:fmtScheme></a:themeElements></a:theme>`;
}
