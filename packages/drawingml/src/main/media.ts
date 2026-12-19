import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { type DrawingExtension, readDrawingExtLst } from '../common/ext-lst.js';
import {
    DRAWINGML_MAIN_STRICT_NS,
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
} from '../common/namespace.js';
import { parseUnsignedInt } from '../common/values.js';
import { DrawingMlError, type DrawingMlErrorCode } from '../errors.js';

/** 嵌入的 WAV 声音声明（CT_EmbeddedWAVAudioFile）。
 * @public
 */
export interface DrawingEmbeddedWavAudioFile {
    readonly embed: string;
    readonly name: string | undefined;
}

/** CD 音轨与轨内偏移，time 以秒为单位。
 * @public
 */
export interface DrawingAudioCdTime {
    readonly track: number;
    readonly time: number | undefined;
}

/** DrawingML 媒体选择组（EG_Media）。link 和 embed 原样记录关系 ID。
 * @public
 */
export type DrawingMedia =
    | {
          readonly type: 'audioCd';
          readonly st: DrawingAudioCdTime;
          readonly end: DrawingAudioCdTime;
          readonly extLst: readonly DrawingExtension[];
      }
    | ({ readonly type: 'wavAudioFile' } & DrawingEmbeddedWavAudioFile)
    | {
          readonly type: 'audioFile' | 'videoFile';
          readonly link: string;
          readonly contentType: string | undefined;
          readonly extLst: readonly DrawingExtension[];
      }
    | {
          readonly type: 'quickTimeFile';
          readonly link: string;
          readonly extLst: readonly DrawingExtension[];
      };

function invalid(
    tag: XmlStartTag,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    reason: string,
): never {
    throw new DrawingMlError(errorCode, `${reason} in <a:${tag.name}> in ${partPath}`, {
        path: partPath,
    });
}

function relationship(
    tag: XmlStartTag,
    name: 'embed' | 'link',
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
) {
    const ns = dmlNs === DRAWINGML_MAIN_STRICT_NS ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    return tag.attr(name, ns) ?? invalid(tag, errorCode, partPath, `Missing required r:${name}`);
}

function readEmpty(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
) {
    r.readChildren((child) => {
        if (child.namespace === dmlNs)
            invalid(tag, errorCode, partPath, `Unexpected <a:${child.name}>`);
    });
}

export function readEmbeddedWav(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingEmbeddedWavAudioFile {
    const embed = relationship(tag, 'embed', dmlNs, errorCode, partPath);
    readEmpty(r, tag, dmlNs, errorCode, partPath);
    return { embed, name: tag.attr('name') };
}

/** 在宿主已定位的媒体元素上读取单个声明，不访问媒体资源。
 * @public
 */
export function readDrawingMedia(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingMedia {
    const type = tag.name;
    if (type === 'wavAudioFile')
        return { type, ...readEmbeddedWav(r, tag, dmlNs, errorCode, partPath) };
    function fail(reason: string): never {
        return invalid(tag, errorCode, partPath, reason);
    }
    function point(child: XmlStartTag): DrawingAudioCdTime {
        const raw = child.attr('track') ?? fail(`Missing track on <a:${child.name}>`);
        const track = parseUnsignedInt(raw, `<a:${child.name} track>`, errorCode, partPath, 255);
        const seconds = child.attr('time');
        const time =
            seconds === undefined
                ? undefined
                : parseUnsignedInt(seconds, `<a:${child.name} time>`, errorCode, partPath);
        readEmpty(r, child, dmlNs, errorCode, partPath);
        return { track, time };
    }
    if (
        type !== 'audioCd' &&
        type !== 'audioFile' &&
        type !== 'videoFile' &&
        type !== 'quickTimeFile'
    )
        return fail('Unknown media element');
    const file =
        type === 'audioCd'
            ? undefined
            : ({ type, link: relationship(tag, 'link', dmlNs, errorCode, partPath) } as const);
    let st: DrawingAudioCdTime | undefined;
    let end: DrawingAudioCdTime | undefined;
    let extensions: readonly DrawingExtension[] | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (type === 'audioCd' && !end) {
            if (!st && child.name === 'st') st = point(child);
            else if (st && child.name === 'end') end = point(child);
            else fail(`Expected <a:${st ? 'end' : 'st'}> before <a:${child.name}>`);
        } else if (child.name === 'extLst' && !extensions) {
            extensions = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
        } else fail(`Unexpected <a:${child.name}>`);
    });
    const extLst = extensions ?? [];
    if (!file)
        return {
            type: 'audioCd',
            st: st ?? fail('Missing <a:st>'),
            end: end ?? fail('Missing <a:end>'),
            extLst,
        };
    if (file.type === 'quickTimeFile') return { type: file.type, link: file.link, extLst };
    return { type: file.type, link: file.link, contentType: tag.attr('contentType'), extLst };
}
