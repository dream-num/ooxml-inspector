import {
    DRAWINGML_MAIN_NS,
    DrawingMlError,
    parseDrawingCoordinate32,
    readDrawingColor,
} from '@ooxml-inspector/drawingml';
import type { DrawingColor, DrawingCoordinate } from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { PRESENTATION_NS } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import type { PptxErrorCode } from '../../errors.js';
import type { SlideContext } from '../common-slide/context.js';
import { type UnknownExtension, readExtLst } from './ext-lst.js';

const P15_NS = 'http://schemas.microsoft.com/office/powerpoint/2012/main';
const slideUris = {
    sldLayout: '{DCECCB84-F9BA-43D5-87BE-67443E8EF086}',
    sldMaster: '{27BBF7A9-308A-43DC-89C8-2F10F3537804}',
    handoutMaster: '{56416CCD-93CA-4268-BC5B-53C4BB910035}',
    notesMaster: '{620B2872-D7B9-4A21-9093-7833F8D536E1}',
};

/** 扩展参考线。数值位置以母版单位表示，省略时不补默认值。 @public */
export interface ExtendedGuide {
    readonly id: number;
    readonly name: string | undefined;
    readonly orient: 'horz' | 'vert' | undefined;
    readonly pos: DrawingCoordinate | undefined;
    readonly userDrawn: boolean | undefined;
    readonly clr: DrawingColor;
    readonly extLst: readonly UnknownExtension[];
}

/** 演示文稿、版式或母版声明的参考线列表（MS-PPTX §2.4.3.4）。 @public */
export interface GuideListExtension<
    T extends 'sldGuideLst' | 'notesGuideLst' = 'sldGuideLst' | 'notesGuideLst',
> {
    readonly type: T;
    readonly uri: string;
    readonly guide: readonly ExtendedGuide[];
    readonly extLst: readonly UnknownExtension[];
}

function readList<T extends GuideListExtension['type']>(
    r: XmlReader,
    uri: string,
    type: T,
    code: PptxErrorCode,
    path: string,
): GuideListExtension<T> {
    function fail(reason: string): never {
        throw new PptxError(code, `${reason} in ${path}`, { path });
    }
    // MS-PPTX §5.2 的 clr 与 extLst 类型引用 Transitional 命名空间。
    const extensions = () => readExtLst(r, PRESENTATION_NS, code, path);
    function readGuide(tag: XmlStartTag): ExtendedGuide {
        const id =
            parseUnsignedInt(tag.attr('id') ?? fail('Missing guide/@id')) ??
            fail('Invalid guide/@id');
        const orientation = tag.attr('orient');
        const orient = orientation === undefined ? undefined : trimXmlWs(orientation);
        if (orient !== undefined && orient !== 'horz' && orient !== 'vert')
            fail('Invalid guide/@orient');
        const pos = tag.attr('pos');
        const drawn = tag.attr('userDrawn');
        let clr: DrawingColor | undefined;
        let extLst: readonly UnknownExtension[] | undefined;
        r.readChildren((child) => {
            if (child.namespace !== P15_NS) return;
            if (child.name === 'clr' && clr === undefined)
                clr = readDrawingColor(r, DRAWINGML_MAIN_NS, 'p15:clr', 'INVALID_DRAWING', path);
            else if (child.name === 'extLst' && clr !== undefined && extLst === undefined)
                extLst = extensions();
            else fail(`Unexpected <${child.name}> in p15:guide`);
        });
        return {
            id,
            name: tag.attr('name'),
            orient,
            pos:
                pos === undefined
                    ? undefined
                    : parseDrawingCoordinate32(pos, 'guide/@pos', 'INVALID_DRAWING', path),
            userDrawn:
                drawn === undefined
                    ? undefined
                    : (parseXmlBoolean(drawn) ?? fail('Invalid guide/@userDrawn')),
            clr: clr ?? fail('Missing p15:clr in guide'),
            extLst: extLst ?? [],
        };
    }
    let result: GuideListExtension<T> | undefined;
    try {
        r.readChildren((tag) => {
            if (result !== undefined || tag.namespace !== P15_NS || tag.name !== type)
                fail(`Expected a single p15:${type} in ext`);
            const guide: ExtendedGuide[] = [];
            let extLst: readonly UnknownExtension[] | undefined;
            r.readChildren((child) => {
                if (child.namespace !== P15_NS) return;
                if (extLst !== undefined) fail(`Unexpected element after extLst in ${type}`);
                if (child.name === 'guide') guide.push(readGuide(child));
                else if (child.name === 'extLst') extLst = extensions();
                else fail(`Unexpected <${child.name}> in ${type}`);
            });
            result = { type, uri, guide, extLst: extLst ?? [] };
        });
    } catch (err) {
        if (err instanceof DrawingMlError)
            throw new PptxError(code, err.message, { path, cause: err });
        throw err;
    }
    return result ?? fail(`Missing p15:${type} in ext`);
}

export function readPresentationExtensions(r: XmlReader, ns: string, path: string) {
    return readExtLst(r, ns, 'INVALID_PRESENTATION', path, (_reader, _tag, uri) => {
        switch (uri.toUpperCase()) {
            case '{EFAFB233-063F-42B5-8137-9DF3F51BA10A}':
                return readList(r, uri, 'sldGuideLst', 'INVALID_PRESENTATION', path);
            case '{2D200454-40CA-4A62-9FC3-DE9A4176ACB9}':
                return readList(r, uri, 'notesGuideLst', 'INVALID_PRESENTATION', path);
            default:
                return undefined;
        }
    });
}

export function readMasterExtensions(
    ctx: SlideContext,
    host: keyof typeof slideUris,
    tag?: XmlStartTag,
) {
    const { r, pmlNs, code, path } = ctx;
    return {
        extLstMod: tag ? ctx.bool(tag, 'mod') : undefined,
        extLst: tag
            ? readExtLst(r, pmlNs, code, path, (_reader, _tag, uri) =>
                  uri.toUpperCase() === slideUris[host]
                      ? readList(r, uri, 'sldGuideLst', code, path)
                      : undefined,
              )
            : [],
    };
}
