import { readXml } from '@ooxml-inspector/xml';
import { expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
} from '../src/common/namespace.js';
import { readDrawingMedia } from '../src/main/media.js';

function parse(input: string, strict = false) {
    const ns = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
    return readXml(
        `<root xmlns:a="${ns}" xmlns:x="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}"><a:${input}</root>`,
        (r) => {
            r.readRoot();
            let result: ReturnType<typeof readDrawingMedia> | undefined;
            r.readChildren((tag) => {
                result = readDrawingMedia(r, tag, ns, 'INVALID_DRAWING', '/drawing.xml');
            });
            return result;
        },
    );
}
it.each([false, true])('按宿主关系命名空间读取文件，保留省略和显式空串（Strict=%s）', (strict) => {
    expect(parse('audioFile x:link=""/>', strict)).toStrictEqual({
        type: 'audioFile',
        link: '',
        contentType: undefined,
        extLst: [],
    });
    const video = parse(
        'videoFile x:link="v" contentType="video/mp4"><a:extLst><a:ext uri="u"><x:data/></a:ext></a:extLst></a:videoFile>',
        strict,
    );
    expect(video?.type === 'videoFile' && video.extLst[0]?.node.children()[0]?.name).toBe('data');
    expect(video).toMatchObject({
        type: 'videoFile',
        link: 'v',
        contentType: 'video/mp4',
        extLst: [{ uri: 'u' }],
    });
    expect(parse('quickTimeFile x:link="qt"/>', strict)).toStrictEqual({
        type: 'quickTimeFile',
        link: 'qt',
        extLst: [],
    });
    expect(parse('wavAudioFile x:embed="w"/>', strict)).toStrictEqual({
        type: 'wavAudioFile',
        embed: 'w',
        name: undefined,
    });
    expect(parse('wavAudioFile x:embed="w" name=""/>', strict)).toMatchObject({ name: '' });
});
it('按声明保留 CD 轨号和秒数，区分省略与显式零', () => {
    expect(
        parse('audioCd><a:st track="0"/><a:end track="255" time="0"/><a:extLst/></a:audioCd>'),
    ).toStrictEqual({
        type: 'audioCd',
        st: { track: 0, time: undefined },
        end: { track: 255, time: 0 },
        extLst: [],
    });
    expect(
        parse('audioCd><a:st track="1" time="4294967295"/><a:end track="1"/></a:audioCd>'),
    ).toMatchObject({ st: { time: 4294967295 } });
});
it.each([
    'audioFile link="x"/>',
    'videoFile x:embed="a"/>',
    'quickTimeFile/>',
    'wavAudioFile x:link="a"/>',
    'wavAudioFile x:embed="w"><a:extLst/></a:wavAudioFile>',
    'audioFile x:link="a"><a:extLst/><a:extLst/></a:audioFile>',
    'videoFile x:link="v"><a:extLst><a:ext/></a:extLst></a:videoFile>',
    'audioCd/>',
    'audioCd><a:st track="1"/></a:audioCd>',
    ...[
        '<a:end track="1"/>',
        '<a:st/>',
        '<a:st track="256"/>',
        '<a:st track="2" time="-1"/>',
        '<a:st track="2" time="4294967296"/>',
        '<a:st track="1"><a:x/></a:st>',
        '<a:st track="1"/><a:st track="2"/>',
        '<a:extLst/><a:st track="1"/>',
    ].map((st) => `audioCd>${st}<a:end track="1"/></a:audioCd>`),
])('拒绝不合法的媒体声明 %s', (input) => {
    expect(() => parse(input)).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
    );
});
