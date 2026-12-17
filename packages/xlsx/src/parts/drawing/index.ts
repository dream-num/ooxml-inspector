import {
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
    parseDrawingCoordinate,
    readDrawingBlipFill,
    readDrawingGroupShapeProperties,
    readDrawingNonVisualConnectorProps,
    readDrawingNonVisualGraphicFrameProps,
    readDrawingNonVisualGroupShapeProps,
    readDrawingNonVisualPictureProps,
    readDrawingNonVisualShapeProps,
    readDrawingPoint2D,
    readDrawingShapeProperties,
    readDrawingSize2D,
    readDrawingTextBody,
    readDrawingTransform2D,
    readNonVisualDrawingProps,
} from '@ooxml-inspector/drawingml';
import type {
    DrawingBlipFill,
    DrawingCoordinate,
    DrawingGroupShapeProperties,
    DrawingMlErrorCode,
    DrawingNonVisualConnectorProps,
    DrawingNonVisualGraphicFrameProps,
    DrawingNonVisualGroupShapeProps,
    DrawingNonVisualPictureProps,
    DrawingNonVisualProps,
    DrawingNonVisualShapeProps,
    DrawingPoint2D,
    DrawingShapeProperties,
    DrawingSize2D,
    DrawingTextBody,
    DrawingTransform2D,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import { XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';

const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const XDR_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';

/**
 * 单元格锚点坐标（`<xdr:from>` / `<xdr:to>`，ECMA-376 Part 1 §20.5.2.15 `CT_Marker`）。
 * `col` 与 `row` 为 0-based 整数索引；`colOff` 与 `rowOff` 为 EMU 偏移量（或度量串）。
 * @public
 */
export interface DrawingMarker {
    readonly col: number;
    readonly colOff: DrawingCoordinate;
    readonly row: number;
    readonly rowOff: DrawingCoordinate;
}

/**
 * 双单元格锚点编辑行为（`ST_EditAs`，ECMA-376 Part 1 §20.5.3.2）。
 * @public
 */
export type DrawingEditAs = 'twoCell' | 'oneCell' | 'absolute';

/**
 * 锚点客户端标志（`<xdr:clientData>`，ECMA-376 Part 1 §20.5.2.3 `CT_AnchorClientData`）。
 * @public
 */
export interface DrawingClientData {
    readonly fLocksWithSheet: boolean | undefined;
    readonly fPrintsWithSheet: boolean | undefined;
}

/**
 * `<a:graphic>` 图形载荷摘要（`a:graphicData uri` 与图表关系 `chartRId`）。
 * @public
 */
export interface DrawingGraphic {
    readonly uri: string;
    readonly chartRId: string | undefined;
}

/**
 * 工作表形状对象（`<xdr:sp>`，ECMA-376 Part 1 §20.5.2.29 `CT_Shape`）。
 * @public
 */
export interface DrawingShapeObject {
    readonly type: 'sp';
    readonly macro: string | undefined;
    readonly textlink: string | undefined;
    readonly fLocksText: boolean | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvSpPr: DrawingNonVisualShapeProps;
    readonly spPr: DrawingShapeProperties;
    readonly txBody: DrawingTextBody | undefined;
}

/**
 * 工作表图片对象（`<xdr:pic>`，ECMA-376 Part 1 §20.5.2.25 `CT_Picture`）。
 * @public
 */
export interface DrawingPictureObject {
    readonly type: 'pic';
    readonly macro: string | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvPicPr: DrawingNonVisualPictureProps;
    readonly blipFill: DrawingBlipFill;
    readonly spPr: DrawingShapeProperties;
}

/**
 * 工作表连接线对象（`<xdr:cxnSp>`，ECMA-376 Part 1 §20.5.2.13 `CT_Connector`）。
 * @public
 */
export interface DrawingConnectorObject {
    readonly type: 'cxnSp';
    readonly macro: string | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvCxnSpPr: DrawingNonVisualConnectorProps;
    readonly spPr: DrawingShapeProperties;
}

/**
 * 工作表图形框架对象（`<xdr:graphicFrame>`，常见承载 `<c:chart>`，ECMA-376 Part 1 §20.5.2.16）。
 * @public
 */
export interface DrawingGraphicFrameObject {
    readonly type: 'graphicFrame';
    readonly macro: string | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvGraphicFramePr: DrawingNonVisualGraphicFrameProps;
    readonly xfrm: DrawingTransform2D;
    readonly graphic: DrawingGraphic;
}

/**
 * 工作表组合图形对象（`<xdr:grpSp>`，ECMA-376 Part 1 §20.5.2.17 `CT_GroupShape`）。
 * @public
 */
export interface DrawingGroupShapeObject {
    readonly type: 'grpSp';
    readonly cNvPr: DrawingNonVisualProps;
    readonly cNvGrpSpPr: DrawingNonVisualGroupShapeProps;
    readonly grpSpPr: DrawingGroupShapeProperties;
    readonly children: readonly DrawingObject[];
}

/**
 * 外部内容部件引用对象（`<xdr:contentPart>`，ECMA-376 Part 1 §20.5.2.12 `CT_Rel`）。
 * @public
 */
export interface DrawingContentPartObject {
    readonly type: 'contentPart';
    readonly rId: string;
}

/**
 * 锚点内承载的图形对象联合类型（`EG_ObjectChoices`）。
 * @public
 */
export type DrawingObject =
    | DrawingShapeObject
    | DrawingPictureObject
    | DrawingConnectorObject
    | DrawingGraphicFrameObject
    | DrawingGroupShapeObject
    | DrawingContentPartObject;

/**
 * 工作表绘图锚点联合类型（`EG_Anchor`：`twoCellAnchor` / `oneCellAnchor` / `absoluteAnchor`）。
 * @public
 */
export type DrawingAnchor =
    | {
          readonly type: 'twoCellAnchor';
          readonly editAs: DrawingEditAs | undefined;
          readonly from: DrawingMarker;
          readonly to: DrawingMarker;
          readonly object: DrawingObject;
          readonly clientData: DrawingClientData;
      }
    | {
          readonly type: 'oneCellAnchor';
          readonly from: DrawingMarker;
          readonly ext: DrawingSize2D;
          readonly object: DrawingObject;
          readonly clientData: DrawingClientData;
      }
    | {
          readonly type: 'absoluteAnchor';
          readonly pos: DrawingPoint2D;
          readonly ext: DrawingSize2D;
          readonly object: DrawingObject;
          readonly clientData: DrawingClientData;
      };

/**
 * SpreadsheetML 绘图 Part（`xl/drawings/drawing*.xml`，ECMA-376 Part 1 §20.5.2.35 `CT_Drawing`）的 1:1 忠实只读模型。
 * @public
 */
export interface DrawingPart extends XmlPartModel {
    readonly anchors: readonly DrawingAnchor[];
}

interface DrawingNsContext {
    readonly xdrNs: string;
    readonly dmlNs: string;
    readonly chartNs: string;
    readonly relNs: string;
}

const EDIT_AS_VALUES = new Set<string>(['twoCell', 'oneCell', 'absolute']);
const OBJECT_NAMES = new Set<string>([
    'sp',
    'grpSp',
    'graphicFrame',
    'cxnSp',
    'pic',
    'contentPart',
]);
const XML_INT_PATTERN = /^[+-]?\d+$/;
const MAX_SIGNED_INT = 2147483647;
const MAX_GROUP_DEPTH = 32;

/**
 * 流式解析 `xl/drawings/drawing*.xml` 为忠实的 {@link DrawingPart}。
 */
export function parseDrawingPart(part: Part): DrawingPart {
    const bytes = part.bytes();
    const partPath = part.path;
    const anchors: DrawingAnchor[] = [];

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (
                root.name !== 'wsDr' ||
                (root.namespace !== XDR_NS && root.namespace !== XDR_STRICT_NS)
            ) {
                throw new XlsxError(
                    'INVALID_DRAWING',
                    `Expected root element <xdr:wsDr> in SpreadsheetML Drawing namespace in ${partPath}`,
                    { path: partPath },
                );
            }
            const isStrict = root.namespace === XDR_STRICT_NS;
            const ns: DrawingNsContext = {
                xdrNs: root.namespace,
                dmlNs: isStrict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS,
                chartNs: isStrict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS,
                relNs: isStrict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS,
            };

            r.readChildren((child) => {
                if (child.namespace !== ns.xdrNs) {
                    return;
                }
                switch (child.name) {
                    case 'twoCellAnchor':
                        anchors.push(readTwoCellAnchor(r, child, ns, partPath));
                        return;
                    case 'oneCellAnchor':
                        anchors.push(readOneCellAnchor(r, ns, partPath));
                        return;
                    case 'absoluteAnchor':
                        anchors.push(readAbsoluteAnchor(r, ns, partPath));
                        return;
                    default:
                        throw new XlsxError(
                            'INVALID_DRAWING',
                            `Unexpected element <xdr:${child.name}> in <xdr:wsDr> in ${partPath}`,
                            { path: partPath },
                        );
                }
            });
        });
    } catch (err) {
        if (err instanceof XmlError || err instanceof DrawingMlError) {
            throw new XlsxError('INVALID_DRAWING', `Invalid drawing XML: ${err.message}`, {
                path: partPath,
                cause: err,
            });
        }
        throw err;
    }

    return {
        path: partPath,
        rawPart: part,
        anchors,
        xmlDocument: createLazyXmlDocument(bytes),
    };
}

function readTwoCellAnchor(
    r: XmlReader,
    tag: XmlStartTag,
    ns: DrawingNsContext,
    partPath: string,
): DrawingAnchor {
    const rawEditAs = tag.attr('editAs');
    let editAs: DrawingEditAs | undefined;
    if (rawEditAs !== undefined) {
        const t = trimXmlWs(rawEditAs);
        if (!EDIT_AS_VALUES.has(t)) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Invalid editAs ${JSON.stringify(rawEditAs)} on <xdr:twoCellAnchor> in ${partPath}`,
                { path: partPath },
            );
        }
        editAs = t as DrawingEditAs;
    }

    let from: DrawingMarker | undefined;
    let to: DrawingMarker | undefined;
    let object: DrawingObject | undefined;
    let clientData: DrawingClientData | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'from' && stage === 0) {
            stage = 1;
            from = readMarker(r, ns, 'from', partPath);
            return;
        }
        if (child.name === 'to' && stage === 1) {
            stage = 2;
            to = readMarker(r, ns, 'to', partPath);
            return;
        }
        if (OBJECT_NAMES.has(child.name) && stage === 2) {
            stage = 3;
            object = readDrawingObject(r, child, ns, partPath, 0);
            return;
        }
        if (child.name === 'clientData' && stage === 3) {
            stage = 4;
            clientData = readClientData(child, partPath);
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:twoCellAnchor> in ${partPath}`,
            { path: partPath },
        );
    });

    if (
        from === undefined ||
        to === undefined ||
        object === undefined ||
        clientData === undefined
    ) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:twoCellAnchor> requires from, to, object, and clientData in ${partPath}`,
            { path: partPath },
        );
    }

    return { type: 'twoCellAnchor', editAs, from, to, object, clientData };
}

function readOneCellAnchor(r: XmlReader, ns: DrawingNsContext, partPath: string): DrawingAnchor {
    let from: DrawingMarker | undefined;
    let ext: DrawingSize2D | undefined;
    let object: DrawingObject | undefined;
    let clientData: DrawingClientData | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'from' && stage === 0) {
            stage = 1;
            from = readMarker(r, ns, 'from', partPath);
            return;
        }
        if (child.name === 'ext' && stage === 1) {
            stage = 2;
            ext = readDrawingSize2D(child, '<xdr:ext>', 'INVALID_DRAWING', partPath);
            return;
        }
        if (OBJECT_NAMES.has(child.name) && stage === 2) {
            stage = 3;
            object = readDrawingObject(r, child, ns, partPath, 0);
            return;
        }
        if (child.name === 'clientData' && stage === 3) {
            stage = 4;
            clientData = readClientData(child, partPath);
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:oneCellAnchor> in ${partPath}`,
            { path: partPath },
        );
    });

    if (
        from === undefined ||
        ext === undefined ||
        object === undefined ||
        clientData === undefined
    ) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:oneCellAnchor> requires from, ext, object, and clientData in ${partPath}`,
            { path: partPath },
        );
    }

    return { type: 'oneCellAnchor', from, ext, object, clientData };
}

function readAbsoluteAnchor(r: XmlReader, ns: DrawingNsContext, partPath: string): DrawingAnchor {
    let pos: DrawingPoint2D | undefined;
    let ext: DrawingSize2D | undefined;
    let object: DrawingObject | undefined;
    let clientData: DrawingClientData | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'pos' && stage === 0) {
            stage = 1;
            pos = readDrawingPoint2D(child, '<xdr:pos>', 'INVALID_DRAWING', partPath);
            return;
        }
        if (child.name === 'ext' && stage === 1) {
            stage = 2;
            ext = readDrawingSize2D(child, '<xdr:ext>', 'INVALID_DRAWING', partPath);
            return;
        }
        if (OBJECT_NAMES.has(child.name) && stage === 2) {
            stage = 3;
            object = readDrawingObject(r, child, ns, partPath, 0);
            return;
        }
        if (child.name === 'clientData' && stage === 3) {
            stage = 4;
            clientData = readClientData(child, partPath);
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:absoluteAnchor> in ${partPath}`,
            { path: partPath },
        );
    });

    if (
        pos === undefined ||
        ext === undefined ||
        object === undefined ||
        clientData === undefined
    ) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:absoluteAnchor> requires pos, ext, object, and clientData in ${partPath}`,
            { path: partPath },
        );
    }

    return { type: 'absoluteAnchor', pos, ext, object, clientData };
}

function readMarker(
    r: XmlReader,
    ns: DrawingNsContext,
    name: 'from' | 'to',
    partPath: string,
): DrawingMarker {
    let col: number | undefined;
    let colOff: DrawingCoordinate | undefined;
    let row: number | undefined;
    let rowOff: DrawingCoordinate | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'col' && stage === 0) {
            stage = 1;
            col = parseNonNegInt(r.readText(), `<xdr:${name}>/<xdr:col>`, partPath);
            return;
        }
        if (child.name === 'colOff' && stage === 1) {
            stage = 2;
            colOff = parseDrawingCoordinate(
                r.readText(),
                `<xdr:${name}>/<xdr:colOff>`,
                'INVALID_DRAWING',
                partPath,
            );
            return;
        }
        if (child.name === 'row' && stage === 2) {
            stage = 3;
            row = parseNonNegInt(r.readText(), `<xdr:${name}>/<xdr:row>`, partPath);
            return;
        }
        if (child.name === 'rowOff' && stage === 3) {
            stage = 4;
            rowOff = parseDrawingCoordinate(
                r.readText(),
                `<xdr:${name}>/<xdr:rowOff>`,
                'INVALID_DRAWING',
                partPath,
            );
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:${name}> in ${partPath}`,
            { path: partPath },
        );
    });

    if (col === undefined || colOff === undefined || row === undefined || rowOff === undefined) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:${name}> requires col, colOff, row, and rowOff in ${partPath}`,
            { path: partPath },
        );
    }
    return { col, colOff, row, rowOff };
}

function readClientData(tag: XmlStartTag, partPath: string): DrawingClientData {
    return {
        fLocksWithSheet: parseOptionalBool(
            tag.attr('fLocksWithSheet'),
            '<xdr:clientData fLocksWithSheet>',
            partPath,
        ),
        fPrintsWithSheet: parseOptionalBool(
            tag.attr('fPrintsWithSheet'),
            '<xdr:clientData fPrintsWithSheet>',
            partPath,
        ),
    };
}

function readDrawingObject(
    r: XmlReader,
    tag: XmlStartTag,
    ns: DrawingNsContext,
    partPath: string,
    depth: number,
): DrawingObject {
    if (depth > MAX_GROUP_DEPTH) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `Group shape nesting depth exceeded limit (${MAX_GROUP_DEPTH}) in ${partPath}`,
            { path: partPath },
        );
    }
    switch (tag.name) {
        case 'sp':
            return readShape(r, tag, ns, partPath);
        case 'pic':
            return readPicture(r, tag, ns, partPath);
        case 'cxnSp':
            return readConnector(r, tag, ns, partPath);
        case 'graphicFrame':
            return readGraphicFrame(r, tag, ns, partPath);
        case 'grpSp':
            return readGroupShape(r, ns, partPath, depth + 1);
        case 'contentPart': {
            const rId = tag.attr('id', ns.relNs);
            if (rId === undefined || trimXmlWs(rId).length === 0) {
                throw new XlsxError(
                    'INVALID_DRAWING',
                    `Missing required r:id attribute on <xdr:contentPart> in ${partPath}`,
                    { path: partPath },
                );
            }
            return { type: 'contentPart', rId };
        }
        default:
            throw new XlsxError(
                'INVALID_DRAWING',
                `Unexpected drawing object <xdr:${tag.name}> in ${partPath}`,
                { path: partPath },
            );
    }
}

function readShape(
    r: XmlReader,
    tag: XmlStartTag,
    ns: DrawingNsContext,
    partPath: string,
): DrawingShapeObject {
    const macro = tag.attr('macro');
    const textlink = tag.attr('textlink');
    const fLocksText = parseOptionalBool(tag.attr('fLocksText'), '<xdr:sp fLocksText>', partPath);
    const fPublished = parseOptionalBool(tag.attr('fPublished'), '<xdr:sp fPublished>', partPath);

    let nv: NvContainer<DrawingNonVisualShapeProps> | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let txBody: DrawingTextBody | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'nvSpPr' && stage === 0) {
            stage = 1;
            nv = readNvContainer(
                r,
                ns,
                'nvSpPr',
                'cNvSpPr',
                readDrawingNonVisualShapeProps,
                partPath,
            );
            return;
        }
        if (child.name === 'spPr' && stage === 1) {
            stage = 2;
            spPr = readDrawingShapeProperties(r, child, ns.dmlNs, 'INVALID_DRAWING', partPath);
            return;
        }
        if (child.name === 'style' && stage === 2) {
            stage = 3;
            return;
        }
        if (child.name === 'txBody' && (stage === 2 || stage === 3)) {
            stage = 4;
            txBody = readDrawingTextBody(r, ns.dmlNs, 'INVALID_DRAWING', partPath);
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:sp> in ${partPath}`,
            { path: partPath },
        );
    });

    if (nv === undefined || spPr === undefined) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:sp> requires <xdr:nvSpPr> and <xdr:spPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        type: 'sp',
        macro,
        textlink,
        fLocksText,
        fPublished,
        cNvPr: nv.cNvPr,
        cNvSpPr: nv.props,
        spPr,
        txBody,
    };
}

function readPicture(
    r: XmlReader,
    tag: XmlStartTag,
    ns: DrawingNsContext,
    partPath: string,
): DrawingPictureObject {
    const macro = tag.attr('macro');
    const fPublished = parseOptionalBool(tag.attr('fPublished'), '<xdr:pic fPublished>', partPath);

    let nv: NvContainer<DrawingNonVisualPictureProps> | undefined;
    let blipFill: DrawingBlipFill | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'nvPicPr' && stage === 0) {
            stage = 1;
            nv = readNvContainer(
                r,
                ns,
                'nvPicPr',
                'cNvPicPr',
                readDrawingNonVisualPictureProps,
                partPath,
            );
            return;
        }
        if (child.name === 'blipFill' && stage === 1) {
            stage = 2;
            blipFill = readDrawingBlipFill(r, child, ns.dmlNs, 'INVALID_DRAWING', partPath);
            return;
        }
        if (child.name === 'spPr' && stage === 2) {
            stage = 3;
            spPr = readDrawingShapeProperties(r, child, ns.dmlNs, 'INVALID_DRAWING', partPath);
            return;
        }
        if (child.name === 'style' && stage === 3) {
            stage = 4;
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:pic> in ${partPath}`,
            { path: partPath },
        );
    });

    if (nv === undefined || blipFill === undefined || spPr === undefined) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:pic> requires <xdr:nvPicPr>, <xdr:blipFill>, and <xdr:spPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return { type: 'pic', macro, fPublished, cNvPr: nv.cNvPr, cNvPicPr: nv.props, blipFill, spPr };
}

function readConnector(
    r: XmlReader,
    tag: XmlStartTag,
    ns: DrawingNsContext,
    partPath: string,
): DrawingConnectorObject {
    const macro = tag.attr('macro');
    const fPublished = parseOptionalBool(
        tag.attr('fPublished'),
        '<xdr:cxnSp fPublished>',
        partPath,
    );

    let nv: NvContainer<DrawingNonVisualConnectorProps> | undefined;
    let spPr: DrawingShapeProperties | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'nvCxnSpPr' && stage === 0) {
            stage = 1;
            nv = readNvContainer(
                r,
                ns,
                'nvCxnSpPr',
                'cNvCxnSpPr',
                readDrawingNonVisualConnectorProps,
                partPath,
            );
            return;
        }
        if (child.name === 'spPr' && stage === 1) {
            stage = 2;
            spPr = readDrawingShapeProperties(r, child, ns.dmlNs, 'INVALID_DRAWING', partPath);
            return;
        }
        if (child.name === 'style' && stage === 2) {
            stage = 3;
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:cxnSp> in ${partPath}`,
            { path: partPath },
        );
    });

    if (nv === undefined || spPr === undefined) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:cxnSp> requires <xdr:nvCxnSpPr> and <xdr:spPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return { type: 'cxnSp', macro, fPublished, cNvPr: nv.cNvPr, cNvCxnSpPr: nv.props, spPr };
}

function readGraphicFrame(
    r: XmlReader,
    tag: XmlStartTag,
    ns: DrawingNsContext,
    partPath: string,
): DrawingGraphicFrameObject {
    const macro = tag.attr('macro');
    const fPublished = parseOptionalBool(
        tag.attr('fPublished'),
        '<xdr:graphicFrame fPublished>',
        partPath,
    );

    let nv: NvContainer<DrawingNonVisualGraphicFrameProps> | undefined;
    let xfrm: DrawingTransform2D | undefined;
    let graphic: DrawingGraphic | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace === ns.xdrNs) {
            if (child.name === 'nvGraphicFramePr' && stage === 0) {
                stage = 1;
                nv = readNvContainer(
                    r,
                    ns,
                    'nvGraphicFramePr',
                    'cNvGraphicFramePr',
                    readDrawingNonVisualGraphicFrameProps,
                    partPath,
                );
                return;
            }
            if (child.name === 'xfrm' && stage === 1) {
                stage = 2;
                xfrm = readDrawingTransform2D(r, child, ns.dmlNs, 'INVALID_DRAWING', partPath);
                return;
            }
            throw new XlsxError(
                'INVALID_DRAWING',
                `Unexpected or out-of-order <xdr:${child.name}> in <xdr:graphicFrame> in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.namespace === ns.dmlNs && child.name === 'graphic' && stage === 2) {
            stage = 3;
            graphic = readGraphic(r, ns, partPath);
            return;
        }
        if (child.namespace === ns.dmlNs) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Unexpected or out-of-order <a:${child.name}> in <xdr:graphicFrame> in ${partPath}`,
                { path: partPath },
            );
        }
    });

    if (nv === undefined || xfrm === undefined || graphic === undefined) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:graphicFrame> requires <xdr:nvGraphicFramePr>, <xdr:xfrm>, and <a:graphic> in ${partPath}`,
            { path: partPath },
        );
    }
    return {
        type: 'graphicFrame',
        macro,
        fPublished,
        cNvPr: nv.cNvPr,
        cNvGraphicFramePr: nv.props,
        xfrm,
        graphic,
    };
}

function readGraphic(r: XmlReader, ns: DrawingNsContext, partPath: string): DrawingGraphic {
    let graphic: DrawingGraphic | undefined;
    r.readChildren((child) => {
        if (child.namespace !== ns.dmlNs) {
            return;
        }
        if (child.name !== 'graphicData' || graphic !== undefined) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Unexpected or duplicate <a:${child.name}> in <a:graphic> in ${partPath}`,
                { path: partPath },
            );
        }
        const uri = child.attr('uri');
        if (uri === undefined) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Missing required uri attribute on <a:graphicData> in ${partPath}`,
                { path: partPath },
            );
        }
        let chartRId: string | undefined;
        r.readChildren((sub) => {
            if (sub.namespace === ns.chartNs && sub.name === 'chart') {
                const rawRId = sub.attr('id', ns.relNs);
                if (rawRId === undefined || trimXmlWs(rawRId).length === 0) {
                    throw new XlsxError(
                        'INVALID_DRAWING',
                        `Missing required r:id attribute on <c:chart> in ${partPath}`,
                        { path: partPath },
                    );
                }
                chartRId = rawRId;
            }
        });
        graphic = { uri: trimXmlWs(uri), chartRId };
    });

    if (graphic === undefined) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<a:graphic> requires <a:graphicData> in ${partPath}`,
            { path: partPath },
        );
    }
    return graphic;
}

function readGroupShape(
    r: XmlReader,
    ns: DrawingNsContext,
    partPath: string,
    depth: number,
): DrawingGroupShapeObject {
    let nv: NvContainer<DrawingNonVisualGroupShapeProps> | undefined;
    let grpSpPr: DrawingGroupShapeProperties | undefined;
    const children: DrawingObject[] = [];
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'nvGrpSpPr' && stage === 0) {
            stage = 1;
            nv = readNvContainer(
                r,
                ns,
                'nvGrpSpPr',
                'cNvGrpSpPr',
                readDrawingNonVisualGroupShapeProps,
                partPath,
            );
            return;
        }
        if (child.name === 'grpSpPr' && stage === 1) {
            stage = 2;
            grpSpPr = readDrawingGroupShapeProperties(
                r,
                child,
                ns.dmlNs,
                'INVALID_DRAWING',
                partPath,
            );
            return;
        }
        if (stage >= 2 && OBJECT_NAMES.has(child.name) && child.name !== 'contentPart') {
            stage = 3;
            children.push(readDrawingObject(r, child, ns, partPath, depth));
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:grpSp> in ${partPath}`,
            { path: partPath },
        );
    });

    if (nv === undefined || grpSpPr === undefined) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:grpSp> requires <xdr:nvGrpSpPr> and <xdr:grpSpPr> in ${partPath}`,
            { path: partPath },
        );
    }
    return { type: 'grpSp', cNvPr: nv.cNvPr, cNvGrpSpPr: nv.props, grpSpPr, children };
}

interface NvContainer<T> {
    readonly cNvPr: DrawingNonVisualProps;
    readonly props: T;
}

function readNvContainer<T>(
    r: XmlReader,
    ns: DrawingNsContext,
    containerName: string,
    secondChildName: string,
    readProps: (
        r: XmlReader,
        tag: XmlStartTag,
        dmlNs: string,
        errorCode: DrawingMlErrorCode,
        partPath: string,
    ) => T,
    partPath: string,
): NvContainer<T> {
    let cNvPr: DrawingNonVisualProps | undefined;
    let props: T | undefined;

    r.readChildren((child) => {
        if (child.namespace !== ns.xdrNs) {
            return;
        }
        if (child.name === 'cNvPr' && cNvPr === undefined && props === undefined) {
            cNvPr = readNonVisualDrawingProps(child, 'INVALID_DRAWING', partPath);
            return;
        }
        if (child.name === secondChildName && cNvPr !== undefined && props === undefined) {
            props = readProps(r, child, ns.dmlNs, 'INVALID_DRAWING', partPath);
            return;
        }
        throw new XlsxError(
            'INVALID_DRAWING',
            `Unexpected or out-of-order <xdr:${child.name}> in <xdr:${containerName}> in ${partPath}`,
            { path: partPath },
        );
    });

    if (cNvPr === undefined || props === undefined) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `<xdr:${containerName}> requires <xdr:cNvPr> and <xdr:${secondChildName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return { cNvPr, props };
}

function trimXmlWs(raw: string): string {
    return raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

function parseNonNegInt(raw: string, context: string, partPath: string): number {
    const trimmed = trimXmlWs(raw);
    if (!XML_INT_PATTERN.test(trimmed)) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `Invalid integer ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    const n = Number(trimmed);
    if (!Number.isSafeInteger(n) || n < 0 || n > MAX_SIGNED_INT) {
        throw new XlsxError(
            'INVALID_DRAWING',
            `Integer out of range ${JSON.stringify(raw)} on ${context} in ${partPath}`,
            { path: partPath },
        );
    }
    return n === 0 ? 0 : n;
}

function parseOptionalBool(
    raw: string | undefined,
    context: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const trimmed = trimXmlWs(raw);
    if (trimmed === '1' || trimmed === 'true') {
        return true;
    }
    if (trimmed === '0' || trimmed === 'false') {
        return false;
    }
    throw new XlsxError(
        'INVALID_DRAWING',
        `Invalid boolean ${JSON.stringify(raw)} on ${context} in ${partPath}`,
        { path: partPath },
    );
}
