import { PartParseContext } from '@ooxml-inspector/drawingml';
import { type XmlReader, type XmlStartTag, readXml } from '@ooxml-inspector/xml';
import { expect } from 'vitest';
import type { WordHost } from '../../src/parts/shared/reader.js';
import { office, strictOffice, strictWord, word } from '../package.js';

const partPath = '/word/header2.xml';
export const hostError = expect.objectContaining({
    name: 'DocxError',
    code: 'INVALID_HEADER',
    path: partPath,
});

/** 使用页眉宿主核对共享读取器的命名空间与错误传播。 */
export function readShared<T>(
    name: string,
    children: string,
    read: (r: XmlReader, host: WordHost, tag: XmlStartTag) => T,
    ns = word,
) {
    const isStrict = ns === strictWord;
    const relNs = (isStrict ? strictOffice : office).slice(0, -'/officeDocument'.length);
    const other = (isStrict ? office : strictOffice).slice(0, -'/officeDocument'.length);
    const xml = `<w:${name} xmlns:w="${ns}" xmlns:r="${relNs}" xmlns:x="${other}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">${children}</w:${name}>`;
    return readXml(xml, (r) => {
        const tag = r.readRoot();
        return read(
            r,
            {
                ns,
                isStrict,
                relNs,
                partPath,
                ctx: new PartParseContext(partPath),
                errorCode: 'INVALID_HEADER',
            },
            tag,
        );
    });
}
