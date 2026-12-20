import {
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
} from '@ooxml-inspector/drawingml';
import { XmlError, readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
    PRESENTATION_STRICT_NS,
} from '../../../src/common/namespace.js';
import { PptxError } from '../../../src/errors.js';
import { SlideContext } from '../../../src/parts/common-slide/context.js';
import { readCommonSlideData } from '../../../src/parts/common-slide/index.js';

const path = '/ppt/slides/slide1.xml';
const cx = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
function parse(body: string, attrs = '', strict = false) {
    const ns = strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS;
    const xml = `<p:cSld xmlns:p="${ns}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}"
 xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}" xmlns:c="${strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS}"
 xmlns:cx="${cx}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ${attrs}>${body}</p:cSld>`;
    return readXml(xml, (r) =>
        readCommonSlideData(new SlideContext(r, ns, 'INVALID_PRESENTATION', path), r.readRoot()),
    );
}
function nv(kind: string, app = '<p:nvPr/>', attrs = '', body = '') {
    return `<p:nv${kind}Pr><p:cNvPr id="1" name="对象"/><p:cNv${kind}Pr${attrs}>${body}</p:cNv${kind}Pr>${app}</p:nv${kind}Pr>`;
}
const groupProps = `${nv('GrpSp')}<p:grpSpPr/>`;
function tree(objects = '') {
    return `<p:spTree>${groupProps}${objects}</p:spTree>`;
}
const content = '<p:contentPart r:id="rel1"/>';
const mod = '<p:extLst mod="1"/>';
const ext = '<p:ext uri="x"><cx:item val="7"/></p:ext>';
const style = `<p:style>
    <a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15%"/></a:schemeClr></a:lnRef>
    <a:fillRef idx="0"/><a:effectRef idx="1"/>
    <a:fontRef idx="major"><a:srgbClr val="123456"/></a:fontRef>
</p:style>`;
const tx = '<p:txBody><a:bodyPr/><a:p><a:r><a:t>文本</a:t></a:r></a:p></p:txBody>';
function shape(app = '<p:nvPr/>', tail = '') {
    return `<p:sp useBgFill="0">${nv('Sp', app, ' txBox="true"')}<p:spPr/>${tail}</p:sp>`;
}
function frame(payload: string, locks = '') {
    return `<p:graphicFrame bwMode="gray">${nv('GraphicFrame', undefined, '', locks)}<p:xfrm/><a:graphic><a:graphicData uri=" data ">${payload}</a:graphicData></a:graphic>${mod}</p:graphicFrame>`;
}
function alternate(branches: string) {
    return `<mc:AlternateContent>${branches}</mc:AlternateContent>`;
}

describe('公共幻灯片画布', () => {
    it('区分省略与空名称，省略与显式空扩展列表均返回空数组', () => {
        const slide = parse(tree());
        expect(slide.name).toBeUndefined();
        expect(slide.bg).toBeUndefined();
        expect(slide.extLst).toEqual([]);
        expect(slide.spTree).toMatchObject({
            type: 'grpSp',
            children: [],
            extLstMod: undefined,
            cNvPr: { id: 1, name: '对象' },
        });
        const explicitEmpty = parse(`${tree()}<p:custDataLst/><p:controls/><p:extLst/>`, 'name=""');
        expect(explicitEmpty.name).toBe('');
        expect(explicitEmpty.extLst).toEqual([]);
    });
    it('读取直接背景填充、效果后的扩展与黑白模式', () => {
        const bg = `<p:bg bwMode="grayWhite"><p:bgPr shadeToTitle="true"><a:solidFill><a:srgbClr val="F0F8FF"/></a:solidFill><a:effectLst/><p:extLst>${ext}</p:extLst></p:bgPr></p:bg>`;
        expect(parse(`${bg}${tree()}`).bg).toMatchObject({
            type: 'bgPr',
            bwMode: 'grayWhite',
            shadeToTitle: true,
            fill: { type: 'solidFill', color: { type: 'srgbClr', val: 'F0F8FF' } },
            extLst: [{ uri: 'x' }],
        });
    });
    it.each([false, true])('直接背景区分效果列表声明与省略 strict=%s', (strict) => {
        const background = (effects: string) =>
            parse(`<p:bg><p:bgPr><a:noFill/>${effects}</p:bgPr></p:bg>${tree()}`, '', strict).bg;
        expect(background('')).toMatchObject({ type: 'bgPr', effectLst: undefined });
        expect(background('<a:effectDag/>')).toMatchObject({ effectLst: undefined });
        expect(background('<a:effectLst/>')).toMatchObject({
            effectLst: { glow: undefined, outerShdw: undefined, softEdge: undefined },
        });
        const color = '<a:schemeClr val="accent1"/>';
        const effects = `<a:glow rad="0">${color}</a:glow><a:outerShdw dist="50" sx="80%">${color}</a:outerShdw><a:softEdge rad="12"/>`;
        expect(background(`<a:effectLst>${effects}</a:effectLst>`)).toMatchObject({
            effectLst: {
                glow: { rad: 0, color: { type: 'schemeClr', val: 'accent1' } },
                outerShdw: { dist: 50, sx: 80000 },
                softEdge: { rad: 12 },
            },
        });
    });
    it.each([
        '<a:glow/>',
        '<a:softEdge/>',
        '<a:softEdge rad="1"/><a:blur/>',
        '<a:softEdge rad="1"/>'.repeat(2),
    ])('背景效果错误保留宿主路径与原因 %#', (body) => {
        expect(() =>
            parse(
                `<p:bg><p:bgPr><a:noFill/><a:effectLst>${body}</a:effectLst></p:bgPr></p:bg>${tree()}`,
            ),
        ).toThrow(
            expect.objectContaining({
                code: 'INVALID_PRESENTATION',
                path,
                cause: expect.any(DrawingMlError),
            }),
        );
    });
    it('主题背景允许省略颜色，保留索引上下界', () => {
        expect(parse(`<p:bg><p:bgRef idx="0"/></p:bg>${tree()}`).bg).toStrictEqual({
            type: 'bgRef',
            bwMode: undefined,
            idx: 0,
            color: undefined,
        });
        expect(
            parse(
                `<p:bg><p:bgRef idx="4294967295"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${tree()}`,
            ).bg,
        ).toMatchObject({ idx: 4294967295, color: { type: 'schemeClr', val: 'bg1' } });
    });
    it('读取文本框、占位符、应用属性与各层扩展', () => {
        const app = `<p:nvPr isPhoto="false" userDrawn="1"><p:ph type="body" orient="vert" sz="half" idx="0" hasCustomPrompt="0"><p:extLst mod="false">${ext}</p:extLst></p:ph><a:videoFile r:link="v"/><p:custDataLst/><p:extLst>${ext}</p:extLst></p:nvPr>`;
        const slide = parse(
            tree(`${shape(app, `${style}${tx}${mod}`)}<p:extLst mod="1">${ext}</p:extLst>`),
        );
        expect(slide.spTree.children[0]).toMatchObject({
            type: 'sp',
            cNvSpPr: { txBox: true },
            useBgFill: false,
            extLstMod: true,
            nvPr: {
                isPhoto: false,
                userDrawn: true,
                media: { type: 'videoFile', link: 'v' },
                ph: {
                    type: 'body',
                    orient: 'vert',
                    sz: 'half',
                    idx: 0,
                    hasCustomPrompt: false,
                    extLstMod: false,
                    extLst: [{ uri: 'x' }],
                },
                extLst: [{ uri: 'x' }],
            },
            txBody: { paragraphs: [{ runs: [{ t: '文本' }] }] },
        });
        expect(slide.spTree.extLstMod).toBe(true);
        const node = slide.spTree.extLst[0]?.node;
        expect(node?.name).toBe('ext');
        expect(node?.namespace).toBe(PRESENTATION_NS);
        expect(node?.children()[0]?.name).toBe('item');
        expect(node?.children()[0]?.namespace).toBe(cx);
        expect(node?.rawStr()).toBe(ext);
        expect(JSON.stringify(slide)).toContain('item');
    });
    it.each([false, true])('读取三类对象的样式、五类锁定及连接端点（Strict=%s）', (strict) => {
        const sp = nv(
            'Sp',
            undefined,
            ' txBox="0"',
            '<a:spLocks noGrp="1" noTextEdit="0"/><a:extLst><a:ext uri="x"><cx:item/></a:ext></a:extLst>',
        );
        const pic = nv(
            'Pic',
            undefined,
            ' preferRelativeResize="false"',
            '<a:picLocks noCrop="1" noChangeAspect="0"/>',
        );
        const line = nv(
            'CxnSp',
            undefined,
            '',
            '<a:cxnSpLocks noMove="1"/><a:stCxn id="9" idx="0"/><a:endCxn id="4" idx="3"/>',
        );
        const root = nv('GrpSp', undefined, '', '<a:grpSpLocks noUngrp="1" noRot="0"/>');
        const group = nv('GrpSp', undefined, '', '<a:grpSpLocks noUngrp="0" noRot="1"/>');
        const xml = `<p:spTree>${root}<p:grpSpPr/>
            <p:sp>${sp}<p:spPr/>${style}</p:sp>
            <p:pic>${pic}<p:blipFill/><p:spPr/>${style}</p:pic>
            <p:cxnSp>${line}<p:spPr/>${style}</p:cxnSp>
            ${frame('', '<a:graphicFrameLocks noGrp="0" noDrilldown="1"/>')}
            <p:grpSp>${group}<p:grpSpPr/></p:grpSp>
        </p:spTree>`;
        const { spTree } = parse(xml, '', strict);
        expect(spTree.cNvGrpSpPr.grpSpLocks).toMatchObject({ noUngrp: true, noRot: false });
        expect(spTree.children).toMatchObject([
            {
                type: 'sp',
                cNvSpPr: {
                    txBox: false,
                    spLocks: { noGrp: true, noTextEdit: false },
                    extLst: [{ uri: 'x' }],
                },
            },
            {
                type: 'pic',
                cNvPicPr: {
                    preferRelativeResize: false,
                    picLocks: { noCrop: true, noChangeAspect: false },
                },
            },
            {
                type: 'cxnSp',
                cNvCxnSpPr: {
                    cxnSpLocks: { noMove: true },
                    stCxn: { id: 9, idx: 0 },
                    endCxn: { id: 4, idx: 3 },
                },
            },
            {
                type: 'graphicFrame',
                cNvGraphicFramePr: { graphicFrameLocks: { noGrp: false, noDrilldown: true } },
            },
            { type: 'grpSp', cNvGrpSpPr: { grpSpLocks: { noUngrp: false, noRot: true } } },
        ]);
        for (const object of spTree.children.slice(0, 3)) {
            expect(object).toHaveProperty('style', {
                lnRef: {
                    idx: 2,
                    color: {
                        type: 'schemeClr',
                        val: 'accent1',
                        transforms: [{ type: 'shade', val: 15000 }],
                    },
                },
                fillRef: { idx: 0, color: undefined },
                effectRef: { idx: 1, color: undefined },
                fontRef: {
                    idx: 'major',
                    color: { type: 'srgbClr', val: '123456', transforms: [] },
                },
            });
        }
    });
    it('三类对象省略样式时不补全引用', () => {
        const objects = `${shape()}<p:pic>${nv('Pic')}<p:blipFill/><p:spPr/></p:pic><p:cxnSp>${nv('CxnSp')}<p:spPr/></p:cxnSp>`;
        expect(parse(tree(objects)).spTree.children).toMatchObject([
            { type: 'sp', style: undefined },
            { type: 'pic', style: undefined },
            { type: 'cxnSp', style: undefined },
        ]);
    });
    it('组合内按顺序保留图片、连接线与内容引用', () => {
        const pic = `<p:pic>${nv('Pic')}<p:blipFill><a:blip r:embed="pic1"/></p:blipFill><p:spPr/>${style}${mod}</p:pic>`;
        const line = `<p:cxnSp>${nv('CxnSp')}<p:spPr/>${style}${mod}</p:cxnSp>`;
        expect(
            parse(tree(`<p:grpSp>${groupProps}${pic}${line}${content}${mod}</p:grpSp>`)).spTree
                .children,
        ).toMatchObject([
            {
                type: 'grpSp',
                extLstMod: true,
                children: [
                    { type: 'pic', blipFill: { blip: { embed: 'pic1' } }, extLstMod: true },
                    { type: 'cxnSp', extLstMod: true },
                    { type: 'contentPart', rId: 'rel1' },
                ],
            },
        ]);
    });
    it('读取表格载荷，分别提取普通图表和扩展图表引用', () => {
        const items = [
            '<a:tbl><a:tblGrid/><c:chart/></a:tbl>',
            '<c:chart r:id="c1"/>',
            '<cx:chart r:id="cx1"/>',
        ]
            .map((payload) => frame(payload))
            .join('');
        expect(parse(tree(items)).spTree.children).toMatchObject([
            {
                type: 'graphicFrame',
                bwMode: 'gray',
                extLstMod: true,
                graphic: {
                    uri: 'data',
                    chartRId: undefined,
                    chartExRId: undefined,
                    table: { tblGrid: [], tr: [] },
                },
            },
            { graphic: { chartRId: 'c1', table: undefined } },
            { graphic: { chartExRId: 'cx1' } },
        ]);
    });
    it('Strict 下按宿主切换填充、图表和关系命名空间', () => {
        const slide = parse(
            `<p:bg><p:bgPr><a:noFill/><a:effectDag/></p:bgPr></p:bg>${tree(`${frame('<c:chart r:id="c2"/>')}${content}`)}`,
            '',
            true,
        );
        expect(slide.bg).toMatchObject({ fill: { type: 'noFill' } });
        expect(slide.spTree.children).toMatchObject([
            { graphic: { chartRId: 'c2' } },
            { rId: 'rel1' },
        ]);
    });
    const choice = `<mc:Choice xmlns:q="urn:q" Requires=" q  cx ">${content}${shape()}</mc:Choice>`;
    const fallback = '<mc:Fallback/>';
    it('按分支作用域解析前缀，区分空回退和缺失回退', () => {
        const branches = `${choice}<mc:Choice Requires="a"/><mc:Fallback>${content}</mc:Fallback>`;
        expect(
            parse(
                tree(
                    `${alternate(branches)}${alternate(choice)}${alternate(`${choice}${fallback}`)}`,
                ),
            ).spTree.children,
        ).toMatchObject([
            {
                type: 'alternateContent',
                choices: [
                    {
                        requires: ' q  cx ',
                        requiresNamespaces: ['urn:q', cx],
                        objects: [{ type: 'contentPart' }, { type: 'sp' }],
                    },
                    { requiresNamespaces: [DRAWINGML_MAIN_NS], objects: [] },
                ],
                fallback: { objects: [{ rId: 'rel1' }] },
            },
            { fallback: undefined },
            { fallback: { objects: [] } },
        ]);
    });

    function invalid(body: string) {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({ name: 'PptxError', code: 'INVALID_PRESENTATION', path }),
        );
    }
    it.each([
        '',
        fallback,
        '<mc:Choice/>',
        '<mc:Choice Requires=" "/>',
        '<mc:Choice Requires="bad"/>',
        '<mc:Choice Requires="a:b"/>',
        '<mc:Choice Requires="xmlns"/>',
        `${choice}${fallback}${fallback}`,
        `${choice}${fallback}${choice}`,
        `${choice}<mc:Fallback><p:sp/></mc:Fallback>`,
    ])('拒绝非法兼容分支 #%#', (branches) => invalid(tree(alternate(branches))));
    it.each([
        '',
        `${tree()}${tree()}`,
        `${tree()}<p:bg><p:bgRef idx="1"/></p:bg>`,
        `${tree()}<p:controls/><p:custDataLst/>`,
        `${tree()}<p:controls/><p:controls/>`,
        '<p:spTree/>',
        tree(`${mod}${content}`),
        tree('<p:extLst mod="yes"/>'),
    ])('拒绝画布与组合结构错误 #%#', invalid);
    it.each([
        '',
        '<p:bgPr/>',
        '<p:bgRef/>',
        '<p:bgRef idx="-1"/>',
        '<p:bgRef idx="4294967296"/>',
        '<p:bgRef idx="1"><a:schemeClr val="bg1"/><a:schemeClr val="bg2"/></p:bgRef>',
        '<p:bgPr><a:noFill/></p:bgPr><p:bgRef idx="1"/>',
        '<p:bgRef idx="0"/><p:bgRef idx="1"/>',
        '<p:bgPr><a:noFill/><a:grpFill/></p:bgPr>',
        '<p:bgPr><a:effectLst/><a:noFill/></p:bgPr>',
        '<p:bgPr><a:noFill/><a:effectLst/><a:effectDag/></p:bgPr>',
        '<p:bgPr><a:noFill/><p:extLst/><a:effectLst/></p:bgPr>',
    ])('拒绝背景结构错误 #%#', (body) => invalid(`<p:bg>${body}</p:bg>${tree()}`));
    it('拒绝非法黑白模式', () => invalid(`<p:bg bwMode="bad"><p:bgRef idx="1"/></p:bg>${tree()}`));
    it.each(['type="bad"', 'orient="bad"', 'sz="bad"', 'idx="-1"', 'hasCustomPrompt="yes"'])(
        '拒绝非法占位符属性 %s',
        (attr) => invalid(tree(shape(`<p:nvPr><p:ph ${attr}/></p:nvPr>`))),
    );
    it.each([
        '<a:videoFile r:link="v"/><p:ph/>',
        '<a:audioFile r:link="a"/><a:videoFile r:link="v"/>',
        '<p:extLst/><p:custDataLst/>',
        '<p:ph><p:extLst mod="2"/></p:ph>',
    ])('拒绝应用属性结构错误 #%#', (body) => invalid(tree(shape(`<p:nvPr>${body}</p:nvPr>`))));
    it.each([
        '<p:sp><p:spPr/></p:sp>',
        shape().replace('<p:nvPr/>', ''),
        shape().replace('<p:cNvSpPr txBox="true"></p:cNvSpPr>', ''),
        shape().replace('<p:spPr/>', ''),
        shape(undefined, `${tx}${style}`),
        shape(undefined, `${style}${style}`),
        `<p:pic>${nv('Pic')}<p:spPr/></p:pic>`,
        `<p:cxnSp>${nv('CxnSp')}</p:cxnSp>`,
        frame('').replace('<p:xfrm/>', ''),
        `<p:graphicFrame>${nv('GraphicFrame')}<p:xfrm/></p:graphicFrame>`,
        frame('').replace(' uri=" data "', ''),
        frame('<c:chart/>'),
        frame('<cx:chart r:id=" "/>'),
        frame('<c:chart r:id="a"/><c:chart r:id="b"/>'),
        '<p:contentPart/>',
        '<p:contentPart r:id=" "/>',
    ])('拒绝形状必填项缺失、重复和乱序 #%#', (item) => invalid(tree(item)));
    it('样式内的 XML 语法错误原样透出', () => {
        expect(() => parse(tree(shape(undefined, '<p:style><a:lnRef idx="1"></p:style>')))).toThrow(
            XmlError,
        );
    });
    it.each([
        tree().replace('id="1"', 'id="-1"'),
        tree(shape(undefined, style.replace(/<a:fontRef.*<\/a:fontRef>/, ''))),
        tree(`<p:sp>${nv('Sp', undefined, '', '<a:spLocks noGrp="bad"/>')}<p:spPr/></p:sp>`),
        tree(`<p:cxnSp>${nv('CxnSp', undefined, '', '<a:stCxn id="1"/>')}<p:spPr/></p:cxnSp>`),
    ])('按宿主错误码包装 DrawingML 错误并保留原始原因 #%#', (xml) => {
        try {
            parse(xml);
        } catch (err) {
            expect(err).toBeInstanceOf(PptxError);
            expect(err).toMatchObject({
                code: 'INVALID_PRESENTATION',
                path,
                cause: expect.any(DrawingMlError),
            });
            return;
        }
        expect.fail('应拒绝非法 DrawingML 声明');
    });
    it('缺少非视觉属性时优先报告结构错误，跳过后续非法图形属性的解析', () => {
        expect(() => parse(tree('<p:sp><p:spPr><a:xfrm rot="bad"/></p:spPr></p:sp>'))).toThrow(
            /nvSpPr/,
        );
    });
    it('组合和兼容分支共同限制递归深度', () => {
        let body = content;
        for (let i = 0; i < 17; i++) {
            body = alternate(
                `<mc:Choice Requires="a"><p:grpSp>${groupProps}${body}</p:grpSp></mc:Choice>`,
            );
        }
        expect(() => parse(tree(body))).toThrow(/nesting/);
    });
});

it('Strict 画布仅识别直接表格载荷', () => {
    const body =
        frame('<a:tbl><a:tblGrid/></a:tbl>') + frame('<other xmlns="urn:test"><a:tbl/></other>');
    expect(parse(tree(body), '', true).spTree.children).toMatchObject([
        { graphic: { table: { tr: [] } } },
        { graphic: { table: undefined } },
    ]);
});
it('表格错误保留 DrawingMlError 原因，拒绝重复直接表格', () => {
    expect(() => parse(tree(frame('<a:tbl/>')))).toThrow(
        expect.objectContaining({
            code: 'INVALID_PRESENTATION',
            cause: expect.any(DrawingMlError),
        }),
    );
    expect(() => parse(tree(frame('<a:tbl><a:tblGrid/></a:tbl><a:tbl/>')))).toThrow(PptxError);
});

it('Strict 画布区分缺省媒体、有效关系与错误关系命名空间', () => {
    const app = (media: string) =>
        parse(tree(shape(`<p:nvPr>${media}</p:nvPr>`)), `xmlns:t="${OFFICE_REL_NS}"`, true).spTree
            .children[0];
    expect(app('')).toMatchObject({ nvPr: { media: undefined } });
    expect(app('<a:wavAudioFile r:embed="wav"/>')).toMatchObject({
        nvPr: { media: { type: 'wavAudioFile', embed: 'wav' } },
    });
    expect(() => app('<a:audioFile t:link="wrong"/>')).toThrowError(
        expect.objectContaining({
            code: 'INVALID_PRESENTATION',
            cause: expect.any(DrawingMlError),
        }),
    );
});

describe('非视觉应用属性的媒体扩展', () => {
    const uri = '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}';
    function read(payload: string, strict = false) {
        const markup = `<p:nvPr><a:audioFile r:link="std"/><p:extLst>${ext}<p:ext uri=" ${uri} ">${payload}</p:ext>${ext}</p:extLst></p:nvPr>`;
        const item = parse(
            tree(shape(markup)),
            `xmlns:m="http://schemas.microsoft.com/office/powerpoint/2010/main" xmlns:t="${OFFICE_REL_NS}"`,
            strict,
        ).spTree.children[0];
        if (item?.type !== 'sp') throw Error('缺少形状');
        return item.nvPr;
    }
    it.each([false, true])(
        '扩展与标准关系并存，嵌套扩展和相邻未知扩展独立保留（Strict=%s）',
        (strict) => {
            const nv = read(
                `<m:media t:embed="e" t:link="l"><m:trim st="0.01s" end="20"/><m:fade in="0" out="7"/><m:bmkLst><m:bmk name="A" time="50"/><m:bmk name="" time="125"/><m:bmk/></m:bmkLst><m:extLst xmlns:p="${PRESENTATION_NS}">${ext}</m:extLst></m:media>`,
                strict,
            );
            expect(nv.media).toMatchObject({ type: 'audioFile', link: 'std' });
            expect(nv.extLst).toMatchObject([
                { type: 'unknown', uri: 'x' },
                {
                    type: 'media',
                    uri,
                    embed: 'e',
                    link: 'l',
                    trim: { st: '0.01s', end: '20' },
                    fade: { in: '0', out: '7' },
                    bmkLst: [
                        { name: 'A', time: '50' },
                        { name: '', time: '125' },
                        { name: undefined, time: undefined },
                    ],
                    extLst: [{ type: 'unknown', uri: 'x' }],
                },
                { type: 'unknown', uri: 'x' },
            ]);
        },
    );
    it('按声明顺序保留重名和时间重复的书签', () => {
        const entry = read(
            '<m:media r:embed="a"><m:bmkLst><m:bmk name="A" time="50"/><m:bmk name="A" time="125"/><m:bmk name="B" time="50"/></m:bmkLst></m:media>',
        ).extLst[1];
        expect(entry).toMatchObject({
            bmkLst: [
                { name: 'A', time: '50' },
                { name: 'A', time: '125' },
                { name: 'B', time: '50' },
            ],
        });
    });
    it('保留无关系声明、空串、缺省与显式空容器', () => {
        expect(read('<m:media/>').extLst[1]).toStrictEqual({
            type: 'media',
            uri,
            embed: undefined,
            link: undefined,
            trim: undefined,
            fade: undefined,
            bmkLst: undefined,
            extLst: [],
        });
        expect(
            read('<m:media r:link=""><m:trim/><m:fade/><m:bmkLst/></m:media>').extLst[1],
        ).toStrictEqual({
            type: 'media',
            uri,
            embed: undefined,
            link: '',
            trim: { st: undefined, end: undefined },
            fade: { in: undefined, out: undefined },
            bmkLst: [],
            extLst: [],
        });
    });
    it.each([
        '',
        '<p:media/>',
        '<m:media/><m:media/>',
        ...[
            '<m:fade/><m:trim/>',
            '<m:trim/><m:trim/>',
            '<m:trim st="bad"/>',
            '<m:fade out="-1"/>',
            '<m:bmkLst><m:bmk time="NaN"/></m:bmkLst>',
            '<m:bmkLst><m:trim/></m:bmkLst>',
            '<m:fade><m:bmk/></m:fade>',
            '<m:extLst><p:ext/></m:extLst>',
            '<m:other/>',
        ].map((body) => `<m:media>${body}</m:media>`),
    ])('拒绝媒体扩展中的非法结构与时间 %s', (payload) => {
        expect(() => read(payload)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PRESENTATION', path }),
        );
    });
});

describe('p14 变更跟踪扩展', () => {
    const ns = 'xmlns:x="http://schemas.microsoft.com/office/powerpoint/2010/main"';
    const creation = '{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}';
    const modification = '{D42A27DB-BD31-4B8C-83A1-F6EECF244321}';
    function entry(uri: string, xml: string) {
        return `<p:ext uri="${uri}">${xml}</p:ext>`;
    }
    it.each([false, true])('按宿主识别并保持重复值与顺序 strict=%s', (strict) => {
        const c = entry(creation, '<x:creationId val="4294967295"/>');
        const m = entry(modification, '<x:modId val="0"/>');
        const sp = shape(`<p:nvPr><p:extLst>${c}${m}</p:extLst></p:nvPr>`);
        const data = parse(`${tree(sp + sp)}<p:extLst>${m}${c}</p:extLst>`, ns, strict);
        expect(data.extLst).toMatchObject([
            { type: 'unknown', uri: modification },
            { type: 'creationId', uri: creation, val: 4294967295 },
        ]);
        const unknown = data.extLst[0];
        expect(unknown?.type === 'unknown' && unknown.node.children()[0]?.name).toBe('modId');
        for (const obj of data.spTree.children)
            expect(obj).toMatchObject({
                nvPr: {
                    extLst: [
                        { type: 'unknown', uri: creation },
                        { type: 'modId', uri: modification, val: 0 },
                    ],
                },
            });
    });
    it.each([
        '',
        '<x:creationId/>',
        '<x:creationId val="-1"/>',
        '<x:creationId val="4294967296"/>',
        '<p:creationId val="1"/>',
        '<x:modId val="1"/>',
        '<x:creationId val="1"/><x:creationId val="2"/>',
        '<x:creationId val="1"><x:bad/></x:creationId>',
    ])('拒绝无效创建标识 %s', (xml) => {
        expect(() => parse(`${tree()}<p:extLst>${entry(creation, xml)}</p:extLst>`, ns)).toThrow(
            PptxError,
        );
    });
    it('修改标识必须有 val', () => {
        expect(() =>
            parse(
                tree(
                    shape(
                        `<p:nvPr><p:extLst>${entry(modification, '<x:modId/>')}</p:extLst></p:nvPr>`,
                    ),
                ),
                ns,
            ),
        ).toThrow(PptxError);
    });
});

describe('图形框架内的 OLE 声明', () => {
    const preview = `<p:pic>${nv('Pic')}<p:blipFill/><p:spPr/></p:pic>`;
    const ole = (body: string, attrs = 'r:id="book"') => `<p:oleObj ${attrs}>${body}</p:oleObj>`;
    const embedded = ole(`<p:embed/>${preview}`);
    const branch = (payload: string) =>
        alternate(`<mc:Choice Requires="cx">${payload}</mc:Choice>`);
    function read(payload: string, strict = false, uri = ' data ') {
        const object = parse(
            tree(frame(payload).replace('uri=" data "', `uri="${uri}"`)),
            '',
            strict,
        ).spTree.children[0];
        if (object?.type !== 'graphicFrame') expect.fail('缺少图形框架');
        return object.graphic.oleObjects;
    }
    it.each([false, true])('按文档顺序保留重复声明、显式零值和预览 strict=%s', (strict) => {
        const result = read(
            ole(
                `<p:embed followColorScheme="textAndBackground"><p:extLst>${ext}</p:extLst></p:embed>${preview}`,
                'name="" imgW="0" imgH="2147483647" showAsIcon="false" r:id="a"',
            ) +
                embedded +
                embedded,
            strict,
        );
        expect(result).toHaveLength(3);
        expect(result[0]).toMatchObject({
            type: 'oleObj',
            name: '',
            imgW: 0,
            imgH: 2147483647,
            showAsIcon: false,
            rId: 'a',
            progId: undefined,
            source: {
                type: 'embed',
                followColorScheme: 'textAndBackground',
                extLst: [{ type: 'unknown', uri: 'x' }],
            },
            pic: { type: 'pic' },
        });
        expect(result[1]).toMatchObject({
            name: undefined,
            imgW: undefined,
            showAsIcon: undefined,
            source: { followColorScheme: undefined, extLst: undefined },
        });
    });
    it('链接只保留声明，Transitional 保留 VML 标识，允许无预览', () => {
        expect(
            read(ole('<p:link updateAutomatic="1"><p:extLst/></p:link>', 'spid="_x0000_s1026"')),
        ).toMatchObject([
            {
                spid: '_x0000_s1026',
                source: { type: 'link', updateAutomatic: true, extLst: [] },
                pic: undefined,
                rId: undefined,
            },
        ]);
    });
    it('嵌套兼容分支不选择生效内容，排除无关包装', () => {
        const a = alternate(
            `<mc:Choice Requires="cx">${ole('<p:embed/>', '')}</mc:Choice><mc:Fallback>${embedded}</mc:Fallback>`,
        );
        expect(read(branch('<cx:chart r:id="a"/>') + branch(a))).toMatchObject([
            {
                type: 'alternateContent',
                choices: [
                    {
                        oleObjects: [
                            {
                                choices: [{ oleObjects: [{ rId: undefined, pic: undefined }] }],
                                fallback: { oleObjects: [{ rId: 'book', pic: { type: 'pic' } }] },
                            },
                        ],
                    },
                ],
            },
        ]);
    });
    it.each([
        ole('<p:embed/>'),
        ole(`<p:embed/>${preview}`, ''),
        ole(`<p:embed/>${preview}`, 'r:id=" "'),
        ole(preview),
        ole(`${preview}<p:link/>`),
        ole(`<p:link/><p:embed/>${preview}`),
        ole('<p:link/><p:link/>'),
        ole(`<p:link/>${preview}${preview}`),
        ole('<p:link updateAutomatic="yes"/>'),
        ole('<p:link><p:extLst mod="0"/></p:link>'),
        ole(`<p:embed followColorScheme="other"/>${preview}`),
        ole('<p:link/>', 'imgW="-1"'),
        ole('<p:link/>', 'imgH="2147483648"'),
        ole('<p:link/>', 'showAsIcon="2"'),
        alternate(`<mc:Choice Requires="cx"/><mc:Fallback>${ole('<p:embed/>')}</mc:Fallback>`),
        branch(ole('<p:pic/>')),
    ])('拒绝错误的 OLE 声明 %#', (entry) => {
        expect(() => read(entry)).toThrow(PptxError);
    });
    it('Strict 要求预览并拒绝 spid', () => {
        expect(() => read(branch(ole('<p:embed/>')), true)).toThrow(PptxError);
        expect(() => read(ole(`<p:link/>${preview}`, 'spid="x"'), true)).toThrow(PptxError);
    });
    it('形状树的 Choice 也允许嵌入对象省略预览图，Fallback 仍校验', () => {
        const value = frame(ole('<p:embed/>'));
        expect(parse(tree(branch(value))).spTree.children[0]).toMatchObject({
            choices: [
                { objects: [{ graphic: { oleObjects: [{ rId: 'book', pic: undefined }] } }] },
            ],
        });
        expect(() =>
            parse(tree(alternate(`<mc:Choice Requires="cx"/><mc:Fallback>${value}</mc:Fallback>`))),
        ).toThrow(/Missing pic/);
    });
    it('仅校验含 OLE 声明的兼容包装', () => {
        expect(read(alternate('<mc:Choice><cx:chart/></mc:Choice>'))).toEqual([]);
        expect(() => read(alternate(`<mc:Choice>${embedded}</mc:Choice>`))).toThrow(/Requires/);
        expect(read(ole(`<p:embed/>${preview}`, ''), true)).toMatchObject([{ rId: undefined }]);
    });
    it.each([false, true])('限制 OLE 兼容分支深度，不误拒无关包装 strict=%s', (strict) => {
        const uri = strict
            ? 'http://purl.oclc.org/ooxml/presentationml/ole'
            : 'http://schemas.openxmlformats.org/presentationml/2006/ole';
        let value = embedded;
        for (let i = 0; i < 32; i++) value = branch(value);
        expect(read(value, strict, uri)).toHaveLength(1);
        expect(() => read(branch(value), strict, uri)).toThrow(/nesting/);
        expect(() => read(branch(branch(value)), strict, uri)).toThrow(/nesting/);
        const chart = value.replace(embedded, '<cx:chart r:id="c"/>');
        expect(read(branch(chart), strict)).toEqual([]);
        expect(read(branch(branch(chart)), strict)).toEqual([]);
        expect(read(branch(branch(chart)) + embedded, strict)).toHaveLength(1);
    });
});

it('文字效果与形状效果独立，非法字符效果保留公共画布的错误路径', () => {
    const object = (effect: string) =>
        tree(
            shape(
                undefined,
                tx.replace('<a:t>', `<a:rPr><a:effectLst>${effect}</a:effectLst></a:rPr><a:t>`),
            ),
        );
    const data = parse(object('<a:softEdge rad="12700"/>'));
    expect(data.spTree.children[0]).toMatchObject({
        spPr: { effectLst: undefined },
        txBody: { paragraphs: [{ runs: [{ rPr: { effectLst: { softEdge: { rad: 12700 } } } }] }] },
    });
    expect(() => parse(object('<a:softEdge/>'))).toThrow(
        expect.objectContaining({
            code: 'INVALID_PRESENTATION',
            path,
            cause: expect.any(DrawingMlError),
        }),
    );
});

it('文本框与外层形状的三维轮廓分别读取', () => {
    const obj = shape(
        undefined,
        tx.replace(
            '<a:bodyPr/>',
            '<a:bodyPr><a:spAutoFit/><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d contourW="12700"/></a:bodyPr>',
        ),
    ).replace('<p:spPr/>', '<p:spPr><a:sp3d contourW="0"/></p:spPr>');
    expect(parse(tree(obj)).spTree.children[0]).toMatchObject({
        spPr: { sp3d: { contourW: 0 } },
        txBody: { bodyPr: { scene3d: { lightRig: { dir: 't' } }, sp3d: { contourW: 12700 } } },
    });
});

describe('画布与对象的自定义数据列表', () => {
    it.each([false, true])('保留每个宿主的重复引用和省略态 strict=%s', (strict) => {
        const app =
            '<p:nvPr><p:custDataLst><p:custData r:id="x"/><p:custData r:id="x"/><p:tags r:id="t"/></p:custDataLst></p:nvPr>';
        const slide = parse(
            `${tree(shape(app))}<p:custDataLst><p:tags r:id=""/></p:custDataLst>`,
            '',
            strict,
        );
        expect(slide.custDataLst).toStrictEqual({ custData: [], tags: { rId: '' } });
        expect(slide.spTree.nvPr.custDataLst).toBeUndefined();
        expect(slide.spTree.children[0]).toMatchObject({
            nvPr: { custDataLst: { custData: [{ rId: 'x' }, { rId: 'x' }], tags: { rId: 't' } } },
        });
        expect(parse(`${tree()}<p:custDataLst/>`, '', strict).custDataLst).toStrictEqual({
            custData: [],
            tags: undefined,
        });
    });
    it.each([
        '<a:tags r:id="x"/>',
        '<a:custData r:id="x"/>',
        '<p:tags/>',
        '<p:custData/>',
        '<p:tags r:id="t"/><p:custData r:id="x"/>',
        '<p:tags r:id="t"/><p:tags r:id="t"/>',
        '<p:custData r:id="x"><p:tags r:id="t"/></p:custData>',
        '<p:tag/>',
    ])('拒绝非法声明 %#', (body) => {
        expect(() => parse(`${tree()}<p:custDataLst>${body}</p:custDataLst>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PRESENTATION', path }),
        );
    });
});

describe('画布控件声明', () => {
    const preview = `<p:pic>${nv('Pic')}<p:blipFill><a:blip r:embed="preview"/></p:blipFill><p:spPr/></p:pic>`;
    const controls = (items: string) => `${tree()}<p:controls>${items}</p:controls>`;
    it('区分缺失和空列表', () => {
        expect(parse(tree()).controls).toBeUndefined();
        expect(parse(controls('')).controls).toEqual([]);
    });
    it.each([false, true])('保留属性、顺序、重复引用及预览，Strict=%s', (strict) => {
        const data = parse(
            controls(
                `<p:control ${strict ? '' : 'spid="2053"'} name="" r:id="rId2" imgW="0" imgH="2147483647" showAsIcon="0"><p:extLst>${ext}</p:extLst>${preview}</p:control><p:control r:id="rId2"/><p:control/>`,
            ),
            '',
            strict,
        );
        expect(data.controls).toMatchObject([
            {
                spid: strict ? undefined : '2053',
                name: '',
                rId: 'rId2',
                imgW: 0,
                imgH: 2147483647,
                showAsIcon: false,
                extLst: [{ uri: 'x' }],
                pic: { type: 'pic' },
            },
            { rId: 'rId2', pic: undefined, showAsIcon: undefined, extLst: undefined },
            { rId: undefined, name: undefined },
        ]);
        expect(data.spTree.children).toEqual([]);
    });
    it.each([
        '<p:control imgW="-1"/>',
        '<p:control imgH="2147483648"/>',
        '<p:control showAsIcon="maybe"/>',
        '<p:control spid="1"/>',
        '<p:control><p:extLst mod="1"/></p:control>',
        `<p:control>${preview}<p:extLst/></p:control>`,
        '<p:control><p:pic/></p:control>',
        '<p:pic/>',
    ])('拒绝非法控件 %#', (item) => {
        expect(() => parse(controls(item), '', true)).toThrow(
            expect.objectContaining({ code: 'INVALID_PRESENTATION', path }),
        );
    });
});
