import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { openWorkbook } from '../../../src/index.js';
import {
    parseCustomPropertiesPart,
    parseExtendedPropertiesPart,
} from '../../../src/parts/doc-props/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const APP_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const APP_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/extendedProperties';
const CUSTOM_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const CUSTOM_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/customProperties';
const VT_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const VT_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes';
const FMTID = '{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';

function makePart(path: string, xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        [path]: strToU8(xml),
    });
    const part = openPackage(archive).part(`/${path}`);
    if (part === undefined) {
        throw new Error(`missing part ${path}`);
    }
    return part;
}

function makeWorkbookZip(opts: {
    appXml?: string;
    customXml?: string;
    strictRel?: boolean;
    extraRels?: string;
}) {
    const relNs = opts.strictRel ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const rels = [
        `<Relationship Id="rId1" Type="${relNs}/officeDocument" Target="xl/workbook.xml"/>`,
    ];
    const entries: Record<string, Uint8Array> = {
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/workbook.xml': strToU8(
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets/></workbook>`,
        ),
    };
    if (opts.appXml !== undefined) {
        const appRelType = opts.strictRel
            ? `${OFFICE_REL_STRICT_NS}/extendedProperties`
            : `${OFFICE_REL_NS}/extended-properties`;
        rels.push(`<Relationship Id="rId2" Type="${appRelType}" Target="docProps/app.xml"/>`);
        entries['docProps/app.xml'] = strToU8(opts.appXml);
    }
    if (opts.customXml !== undefined) {
        const customRelType = opts.strictRel
            ? `${OFFICE_REL_STRICT_NS}/customProperties`
            : `${OFFICE_REL_NS}/custom-properties`;
        rels.push(`<Relationship Id="rId3" Type="${customRelType}" Target="docProps/custom.xml"/>`);
        entries['docProps/custom.xml'] = strToU8(opts.customXml);
    }
    if (opts.extraRels !== undefined) {
        rels.push(opts.extraRels);
    }
    entries['_rels/.rels'] = strToU8(
        `<Relationships xmlns="${REL_NS}">${rels.join('')}</Relationships>`,
    );
    return zipSync(entries);
}

function expectExtendedError(xml: string): void {
    try {
        parseExtendedPropertiesPart(makePart('docProps/app.xml', xml));
        expect.unreachable(`expected INVALID_EXTENDED_PROPERTIES for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe('INVALID_EXTENDED_PROPERTIES');
    }
}

function expectCustomError(xml: string): void {
    try {
        parseCustomPropertiesPart(makePart('docProps/custom.xml', xml));
        expect.unreachable(`expected INVALID_CUSTOM_PROPERTIES for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe('INVALID_CUSTOM_PROPERTIES');
    }
}

describe('parts/doc-props (ExtendedPropertiesPart & CustomPropertiesPart)', () => {
    it('faithfully parses ExtendedPropertiesPart (Transitional & Strict), preserving undefined and xmlDocument()', () => {
        const part = makePart(
            'docProps/app.xml',
            `<Properties xmlns="${APP_NS}" xmlns:vt="${VT_NS}">
                <Application>Microsoft Excel</Application>
                <DocSecurity>0</DocSecurity>
                <ScaleCrop>false</ScaleCrop>
                <HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4></vt:variant></vt:vector></HeadingPairs>
                <TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>Sheet1</vt:lpstr><vt:lpstr>Sheet2</vt:lpstr></vt:vector></TitlesOfParts>
                <Manager>Alice</Manager>
                <Company>Acme</Company>
                <LinksUpToDate>0</LinksUpToDate>
                <SharedDoc>1</SharedDoc>
                <HyperlinkBase>https://example.com/</HyperlinkBase>
                <HLinks><vt:vector size="1" baseType="variant"><vt:variant><vt:lpwstr>https://example.com/a</vt:lpwstr></vt:variant></vt:vector></HLinks>
                <HyperlinksChanged>true</HyperlinksChanged>
                <DigSig><vt:blob>AQID</vt:blob></DigSig>
                <AppVersion>16.0300</AppVersion>
            </Properties>`,
        );

        const parsed = parseExtendedPropertiesPart(part);
        expect(parsed.path).toBe('/docProps/app.xml');
        expect(parsed.rawPart).toBe(part);
        expect(parsed).toMatchObject({
            Application: 'Microsoft Excel',
            AppVersion: '16.0300',
            DocSecurity: 0,
            ScaleCrop: false,
            Manager: 'Alice',
            Company: 'Acme',
            LinksUpToDate: false,
            SharedDoc: true,
            HyperlinkBase: 'https://example.com/',
            HyperlinksChanged: true,
            DigSig: 'AQID',
            Template: undefined,
            Pages: undefined,
            Words: undefined,
            HeadingPairs: {
                type: 'vector',
                baseType: 'variant',
                size: 2,
                items: [
                    { type: 'variant', value: { type: 'lpstr', value: 'Worksheets' } },
                    { type: 'variant', value: { type: 'i4', value: 2 } },
                ],
            },
            TitlesOfParts: {
                type: 'vector',
                baseType: 'lpstr',
                size: 2,
                items: [
                    { type: 'lpstr', value: 'Sheet1' },
                    { type: 'lpstr', value: 'Sheet2' },
                ],
            },
            HLinks: {
                type: 'vector',
                baseType: 'variant',
                size: 1,
                items: [
                    { type: 'variant', value: { type: 'lpwstr', value: 'https://example.com/a' } },
                ],
            },
        });

        const doc = parsed.xmlDocument();
        expect(doc.root.name).toBe('Properties');
        expect(parsed.xmlDocument()).toBe(doc);

        const strictWb = openWorkbook(
            makeWorkbookZip({
                strictRel: true,
                appXml: `<Properties xmlns="${APP_STRICT_NS}" xmlns:vt="${VT_STRICT_NS}"><Application>StrictApp</Application><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>S1</vt:lpstr></vt:vector></TitlesOfParts></Properties>`,
            }),
        );
        const strictApp = strictWb.parts.extendedProperties();
        expect(strictApp?.Application).toBe('StrictApp');
        expect(strictApp?.TitlesOfParts?.items).toEqual([{ type: 'lpstr', value: 'S1' }]);
        expect(strictWb.parts.extendedProperties()).toBe(strictApp);
        expect(strictWb.parts.customProperties()).toBeUndefined();
    });

    it('faithfully parses CustomPropertiesPart across variant types (Transitional & Strict)', () => {
        const part = makePart(
            'docProps/custom.xml',
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}">
                <property fmtid="${FMTID}" pid="2" name="Text"><vt:lpwstr>Hello</vt:lpwstr></property>
                <property fmtid="${FMTID}" pid="3" name="Int32"><vt:i4>-42</vt:i4></property>
                <property fmtid="${FMTID}" pid="4" name="Int64"><vt:i8>9007199254740993</vt:i8></property>
                <property fmtid="${FMTID}" pid="5" name="Uint64"><vt:ui8>18446744073709551615</vt:ui8></property>
                <property fmtid="${FMTID}" pid="6" name="Double"><vt:r8>3.14159</vt:r8></property>
                <property fmtid="${FMTID}" pid="17" name="Float32"><vt:r4>16777217</vt:r4></property>
                <property fmtid="${FMTID}" pid="7" name="Decimal"><vt:decimal>12345678901234567890.1234</vt:decimal></property>
                <property fmtid="${FMTID}" pid="8" name="Flag"><vt:bool>true</vt:bool></property>
                <property fmtid="${FMTID}" pid="9" name="When"><vt:filetime>2026-06-15T12:00:00Z</vt:filetime></property>
                <property fmtid="${FMTID}" pid="10" name="Money"><vt:cy>12.3400</vt:cy></property>
                <property fmtid="${FMTID}" pid="11" name="Err"><vt:error>0x80004005</vt:error></property>
                <property fmtid="${FMTID}" pid="12" name="Id"><vt:clsid>${FMTID}</vt:clsid></property>
                <property fmtid="${FMTID}" pid="13" name="VStream"><vt:vstream version="${FMTID}">AQID</vt:vstream></property>
                <property fmtid="${FMTID}" pid="14" name="Empty"><vt:empty/></property>
                <property fmtid="${FMTID}" pid="15" name="Arr"><vt:array baseType="i4" lBounds="0" uBounds="1"><vt:i4>10</vt:i4><vt:i4>20</vt:i4></vt:array></property>
                <property fmtid="${FMTID}" pid="16" name="Linked" linkTarget="NamedCell"><vt:lpwstr>Val</vt:lpwstr></property>
            </Properties>`,
        );

        const parsed = parseCustomPropertiesPart(part);
        expect(parsed.path).toBe('/docProps/custom.xml');
        expect(parsed.properties).toHaveLength(16);
        expect(parsed.properties[0]).toEqual({
            fmtid: FMTID,
            pid: 2,
            name: 'Text',
            linkTarget: undefined,
            value: { type: 'lpwstr', value: 'Hello' },
        });
        expect(parsed.properties[2]?.value).toEqual({ type: 'i8', value: '9007199254740993' });
        expect(parsed.properties[3]?.value).toEqual({
            type: 'ui8',
            value: '18446744073709551615',
        });
        expect(parsed.properties[5]?.value).toEqual({ type: 'r4', value: 16777216 });
        expect(parsed.properties[6]?.value).toEqual({
            type: 'decimal',
            value: '12345678901234567890.1234',
        });
        expect(parsed.properties[12]?.value).toEqual({
            type: 'vstream',
            version: FMTID,
            value: 'AQID',
        });
        expect(parsed.properties[13]?.value).toEqual({ type: 'empty' });
        expect(parsed.properties[14]?.value).toEqual({
            type: 'array',
            baseType: 'i4',
            lBounds: 0,
            uBounds: 1,
            items: [
                { type: 'i4', value: 10 },
                { type: 'i4', value: 20 },
            ],
        });
        expect(parsed.properties[15]?.linkTarget).toBe('NamedCell');
        expect(parsed.xmlDocument().root.name).toBe('Properties');

        const strictWb = openWorkbook(
            makeWorkbookZip({
                strictRel: true,
                customXml: `<Properties xmlns="${CUSTOM_STRICT_NS}" xmlns:vt="${VT_STRICT_NS}"><property fmtid="${FMTID}" pid="2" name="StrictKey"><vt:bstr>ok</vt:bstr></property></Properties>`,
            }),
        );
        const strictCustom = strictWb.parts.customProperties();
        expect(strictCustom?.properties).toEqual([
            {
                fmtid: FMTID,
                pid: 2,
                name: 'StrictKey',
                linkTarget: undefined,
                value: { type: 'bstr', value: 'ok' },
            },
        ]);
    });

    it('fails fast on invalid extended/custom properties XML, variant mismatches, and broken rels', () => {
        // Extended properties errors
        expectExtendedError(`<NotProps xmlns="${APP_NS}"/>`);
        expectExtendedError(
            `<Properties xmlns="${APP_NS}"><Pages>1</Pages><Pages>2</Pages></Properties>`,
        );
        expectExtendedError(`<Properties xmlns="${APP_NS}"><Pages>abc</Pages></Properties>`);
        expectExtendedError(
            `<Properties xmlns="${APP_NS}"><ScaleCrop>yes</ScaleCrop></Properties>`,
        );
        expectExtendedError(`<Properties xmlns="${APP_NS}"><Unknown>1</Unknown></Properties>`);
        expectExtendedError(
            `<Properties xmlns="${APP_STRICT_NS}" xmlns:vt="${VT_NS}"><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>A</vt:lpstr></vt:vector></TitlesOfParts></Properties>`,
        );
        expectExtendedError(
            `<Properties xmlns="${APP_NS}" xmlns:vt="${VT_NS}"><TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>A</vt:lpstr></vt:vector></TitlesOfParts></Properties>`,
        );
        expectExtendedError(
            `<Properties xmlns="${APP_NS}" xmlns:vt="${VT_NS}"><TitlesOfParts><vt:vector size="1" baseType="variant"><vt:variant><vt:lpstr>A</vt:lpstr></vt:variant></vt:vector></TitlesOfParts></Properties>`,
        );
        expectExtendedError(
            `<Properties xmlns="${APP_NS}" xmlns:vt="${VT_NS}"><DigSig><vt:blob>!!!</vt:blob></DigSig></Properties>`,
        );

        // Custom properties errors
        expectCustomError(`<NotProps xmlns="${CUSTOM_NS}"/>`);
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="bad-guid" pid="2"><vt:i4>1</vt:i4></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="1"><vt:i4>1</vt:i4></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"><vt:i4>1</vt:i4></property><property fmtid="${FMTID}" pid="2"><vt:i4>2</vt:i4></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"/></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"><vt:variant><vt:i4>1</vt:i4></vt:variant></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"><vt:filetime>2026-02-29T00:00:00Z</vt:filetime></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"><vt:i4>1\u00A0</vt:i4></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_STRICT_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"><vt:i4>1</vt:i4></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"><vt:empty>unexpected</vt:empty></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"><vt:null>42</vt:null></property></Properties>`,
        );
        expectCustomError(
            `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="${FMTID}" pid="2"><vt:r4>1e40</vt:r4></property></Properties>`,
        );

        // Broken / duplicate package relationships
        const brokenAppWb = openWorkbook(
            makeWorkbookZip({
                extraRels: `<Relationship Id="rId9" Type="${OFFICE_REL_NS}/extended-properties" Target="docProps/missing.xml"/>`,
            }),
        );
        expect(() => brokenAppWb.parts.extendedProperties()).toThrow(XlsxError);

        const dupCustomWb = openWorkbook(
            makeWorkbookZip({
                customXml: `<Properties xmlns="${CUSTOM_NS}"/>`,
                extraRels: `<Relationship Id="rId9" Type="${OFFICE_REL_NS}/custom-properties" Target="docProps/custom.xml"/>`,
            }),
        );
        expect(() => dupCustomWb.parts.customProperties()).toThrow(XlsxError);
    });
});
