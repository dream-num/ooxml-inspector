import { strToU8, zipSync } from 'fflate';

export const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const strictWord = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
export const office =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
export const strictOffice =
    'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument';

export function documentXml(children = '', attrs = '', ns = word): string {
    return `<w:document xmlns:w="${ns}" ${attrs}>${children}</w:document>`;
}

/** 在内存中构造最小包，关系声明与实际目标可独立替换。 */
export function makePackage({
    xml = documentXml(),
    path = 'word/document.xml',
    relationships = `<Relationship Id="main" Type="${office}" Target="${path}"/>`,
    core,
    entries,
}: {
    xml?: string;
    path?: string;
    relationships?: string;
    core?: string;
    entries?: Record<string, Uint8Array>;
} = {}): Uint8Array {
    return zipSync({
        '[Content_Types].xml':
            strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
            ${core === undefined ? '' : '<Override PartName="/meta/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'}
        </Types>`),
        '_rels/.rels':
            strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            ${relationships}
            ${core === undefined ? '' : '<Relationship Id="props" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="meta/core.xml"/>'}
        </Relationships>`),
        [path]: strToU8(xml),
        ...entries,
        ...(core === undefined ? {} : { 'meta/core.xml': strToU8(core) }),
    });
}
