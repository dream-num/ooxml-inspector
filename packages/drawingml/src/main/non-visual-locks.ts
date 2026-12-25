import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { matchesNamespace } from '../common/namespace.js';
import { parseSignedInt, parseXmlBoolean } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';

/**
 * 连接线端点（`CT_Connection`）声明的目标图形 ID 和连接点索引。
 * @public
 */
export interface DrawingConnection {
    readonly id: number;
    readonly idx: number;
}

/**
 * 形状锁定声明（`a:spLocks`）。
 * @public
 */
export interface DrawingShapeLocks {
    readonly noGrp: boolean | undefined;
    readonly noSelect: boolean | undefined;
    readonly noChangeAspect: boolean | undefined;
    readonly noMove: boolean | undefined;
    readonly noResize: boolean | undefined;
    readonly noRot: boolean | undefined;
    readonly noEditPoints: boolean | undefined;
    readonly noAdjustHandles: boolean | undefined;
    readonly noChangeArrowheads: boolean | undefined;
    readonly noChangeShapeType: boolean | undefined;
    readonly noTextEdit: boolean | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 形状专属非视觉属性（`cNvSpPr`）。
 * @public
 */
export interface DrawingNonVisualShapeProps {
    readonly txBox: boolean | undefined;
    readonly spLocks: DrawingShapeLocks | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 图片锁定声明（`a:picLocks`）。
 * @public
 */
export interface DrawingPictureLocks {
    readonly noGrp: boolean | undefined;
    readonly noSelect: boolean | undefined;
    readonly noChangeAspect: boolean | undefined;
    readonly noMove: boolean | undefined;
    readonly noResize: boolean | undefined;
    readonly noRot: boolean | undefined;
    readonly noEditPoints: boolean | undefined;
    readonly noAdjustHandles: boolean | undefined;
    readonly noChangeArrowheads: boolean | undefined;
    readonly noChangeShapeType: boolean | undefined;
    readonly noCrop: boolean | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 图片专属非视觉属性（`cNvPicPr`）。
 * @public
 */
export interface DrawingNonVisualPictureProps {
    readonly preferRelativeResize: boolean | undefined;
    readonly picLocks: DrawingPictureLocks | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 连接线锁定声明（`a:cxnSpLocks`）。
 * @public
 */
export interface DrawingConnectorLocks {
    readonly noGrp: boolean | undefined;
    readonly noSelect: boolean | undefined;
    readonly noChangeAspect: boolean | undefined;
    readonly noMove: boolean | undefined;
    readonly noResize: boolean | undefined;
    readonly noRot: boolean | undefined;
    readonly noEditPoints: boolean | undefined;
    readonly noAdjustHandles: boolean | undefined;
    readonly noChangeArrowheads: boolean | undefined;
    readonly noChangeShapeType: boolean | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 连接线专属非视觉属性（`cNvCxnSpPr`）。
 * @public
 */
export interface DrawingNonVisualConnectorProps {
    readonly cxnSpLocks: DrawingConnectorLocks | undefined;
    readonly stCxn: DrawingConnection | undefined;
    readonly endCxn: DrawingConnection | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 图形框架锁定声明（`a:graphicFrameLocks`）。
 * @public
 */
export interface DrawingGraphicFrameLocks {
    readonly noGrp: boolean | undefined;
    readonly noSelect: boolean | undefined;
    readonly noChangeAspect: boolean | undefined;
    readonly noMove: boolean | undefined;
    readonly noResize: boolean | undefined;
    readonly noDrilldown: boolean | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 图形框架专属非视觉属性（`cNvGraphicFramePr`）。
 * @public
 */
export interface DrawingNonVisualGraphicFrameProps {
    readonly graphicFrameLocks: DrawingGraphicFrameLocks | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 组合图形锁定声明（`a:grpSpLocks`）。
 * @public
 */
export interface DrawingGroupShapeLocks {
    readonly noGrp: boolean | undefined;
    readonly noSelect: boolean | undefined;
    readonly noChangeAspect: boolean | undefined;
    readonly noMove: boolean | undefined;
    readonly noResize: boolean | undefined;
    readonly noRot: boolean | undefined;
    readonly noUngrp: boolean | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/**
 * 组合图形专属非视觉属性（`cNvGrpSpPr`）。
 * @public
 */
export interface DrawingNonVisualGroupShapeProps {
    readonly grpSpLocks: DrawingGroupShapeLocks | undefined;
    readonly extLst: readonly DrawingExtension[];
}

interface Context {
    readonly dmlNs: string | readonly string[];
    readonly errorCode: DrawingMlErrorCode;
    readonly partPath: string;
}

function flag(tag: XmlStartTag, name: string, ctx: Context): boolean | undefined {
    const raw = tag.attr(name);
    return raw === undefined
        ? undefined
        : parseXmlBoolean(raw, `<${tag.name} ${name}>`, ctx.errorCode, ctx.partPath);
}

function unexpected(child: XmlStartTag, parent: XmlStartTag, ctx: Context): never {
    throw new DrawingMlError(
        ctx.errorCode,
        `Unexpected or out-of-order <a:${child.name}> in <${parent.name}> in ${ctx.partPath}`,
        { path: ctx.partPath },
    );
}

function readCommonLocks(r: XmlReader, tag: XmlStartTag, ctx: Context) {
    let extLst: readonly DrawingExtension[] | undefined;
    r.readChildren((child) => {
        if (!matchesNamespace(child.namespace, ctx.dmlNs)) return;
        if (child.name !== 'extLst' || extLst !== undefined) unexpected(child, tag, ctx);
        extLst = readDrawingExtLst(r, child.namespace, true, ctx.errorCode, ctx.partPath);
    });
    return {
        noGrp: flag(tag, 'noGrp', ctx),
        noSelect: flag(tag, 'noSelect', ctx),
        noChangeAspect: flag(tag, 'noChangeAspect', ctx),
        noMove: flag(tag, 'noMove', ctx),
        noResize: flag(tag, 'noResize', ctx),
        extLst: extLst ?? [],
    };
}

/** 形状、图片和连接线共用 AG_Locking。 */
function readLocking(r: XmlReader, tag: XmlStartTag, ctx: Context): DrawingConnectorLocks {
    return {
        ...readCommonLocks(r, tag, ctx),
        noRot: flag(tag, 'noRot', ctx),
        noEditPoints: flag(tag, 'noEditPoints', ctx),
        noAdjustHandles: flag(tag, 'noAdjustHandles', ctx),
        noChangeArrowheads: flag(tag, 'noChangeArrowheads', ctx),
        noChangeShapeType: flag(tag, 'noChangeShapeType', ctx),
    };
}

function readConnection(r: XmlReader, tag: XmlStartTag, ctx: Context): DrawingConnection {
    const { errorCode, partPath } = ctx;
    const id = tag.attr('id');
    const idx = tag.attr('idx');
    if (id === undefined || idx === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required id/idx on <a:${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    r.readChildren((child) => {
        if (matchesNamespace(child.namespace, ctx.dmlNs)) unexpected(child, tag, ctx);
    });
    // unsignedInt 的值域含 0，词法允许 -0。
    return {
        id: parseSignedInt(id, `<a:${tag.name} id>`, errorCode, partPath, 0, 0xffffffff),
        idx: parseSignedInt(idx, `<a:${tag.name} idx>`, errorCode, partPath, 0, 0xffffffff),
    };
}

function readNonVisualChildren<T>(
    r: XmlReader,
    tag: XmlStartTag,
    ctx: Context,
    lockName: string,
    readLocks: (child: XmlStartTag) => T,
) {
    let locks: T | undefined;
    let stCxn: DrawingConnection | undefined;
    let endCxn: DrawingConnection | undefined;
    let extLst: readonly DrawingExtension[] | undefined;
    let stage = 0;
    r.readChildren((child) => {
        if (!matchesNamespace(child.namespace, ctx.dmlNs)) return;
        if (child.name === lockName && stage === 0) {
            stage = 1;
            locks = readLocks(child);
        } else if (lockName === 'cxnSpLocks' && child.name === 'stCxn' && stage < 2) {
            stage = 2;
            stCxn = readConnection(r, child, ctx);
        } else if (lockName === 'cxnSpLocks' && child.name === 'endCxn' && stage < 3) {
            stage = 3;
            endCxn = readConnection(r, child, ctx);
        } else if (child.name === 'extLst' && stage < 4) {
            stage = 4;
            extLst = readDrawingExtLst(r, child.namespace, true, ctx.errorCode, ctx.partPath);
        } else {
            unexpected(child, tag, ctx);
        }
    });
    return { locks, stCxn, endCxn, extLst: extLst ?? [] };
}

/**
 * 读取形状的 `cNvSpPr`，由宿主提供 DrawingML Main 命名空间。
 * @public
 */
export function readDrawingNonVisualShapeProps(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingNonVisualShapeProps {
    const ctx = { dmlNs, errorCode, partPath };
    const { locks, extLst } = readNonVisualChildren(r, tag, ctx, 'spLocks', (child) => ({
        ...readLocking(r, child, ctx),
        noTextEdit: flag(child, 'noTextEdit', ctx),
    }));
    return { txBox: flag(tag, 'txBox', ctx), spLocks: locks, extLst };
}

/**
 * 读取图片的 `cNvPicPr`，由宿主提供 DrawingML Main 命名空间。
 * @public
 */
export function readDrawingNonVisualPictureProps(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingNonVisualPictureProps {
    const ctx = { dmlNs, errorCode, partPath };
    const { locks, extLst } = readNonVisualChildren(r, tag, ctx, 'picLocks', (child) => ({
        ...readLocking(r, child, ctx),
        noCrop: flag(child, 'noCrop', ctx),
    }));
    return {
        preferRelativeResize: flag(tag, 'preferRelativeResize', ctx),
        picLocks: locks,
        extLst,
    };
}

/**
 * 读取连接线的 `cNvCxnSpPr`，由宿主提供 DrawingML Main 命名空间。
 * @public
 */
export function readDrawingNonVisualConnectorProps(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingNonVisualConnectorProps {
    const ctx = { dmlNs, errorCode, partPath };
    const { locks, stCxn, endCxn, extLst } = readNonVisualChildren(
        r,
        tag,
        ctx,
        'cxnSpLocks',
        (child) => readLocking(r, child, ctx),
    );
    return { cxnSpLocks: locks, stCxn, endCxn, extLst };
}

/**
 * 读取图形框架的 `cNvGraphicFramePr`，由宿主提供 DrawingML Main 命名空间。
 * @public
 */
export function readDrawingNonVisualGraphicFrameProps(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingNonVisualGraphicFrameProps {
    const ctx = { dmlNs, errorCode, partPath };
    const { locks, extLst } = readNonVisualChildren(r, tag, ctx, 'graphicFrameLocks', (child) => ({
        ...readCommonLocks(r, child, ctx),
        noDrilldown: flag(child, 'noDrilldown', ctx),
    }));
    return { graphicFrameLocks: locks, extLst };
}

/**
 * 读取组合图形的 `cNvGrpSpPr`，由宿主提供 DrawingML Main 命名空间。
 * @public
 */
export function readDrawingNonVisualGroupShapeProps(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string | readonly string[],
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingNonVisualGroupShapeProps {
    const ctx = { dmlNs, errorCode, partPath };
    const { locks, extLst } = readNonVisualChildren(r, tag, ctx, 'grpSpLocks', (child) => ({
        ...readCommonLocks(r, child, ctx),
        noRot: flag(child, 'noRot', ctx),
        noUngrp: flag(child, 'noUngrp', ctx),
    }));
    return { grpSpLocks: locks, extLst };
}
