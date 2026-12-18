import { describe, expect, it } from 'vitest';

import { XmlDocument, XmlError } from '../src/index.js';

const NS_A = 'urn:example:a';
const NS_B = 'urn:example:b';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

describe('XmlDocument & XmlNode', () => {
    it('parses elements, namespaces, prefixes, and excludes xmlns declarations from attrs', () => {
        const xml = `<root xmlns="${NS_A}" xmlns:b="${NS_B}" id="1" b:ref="r1">
    <item code="x">hello</item>
    <b:item code="y" b:flag="true"/>
</root>`;

        const doc = XmlDocument.parse(xml);
        expect(doc.root.name).toBe('root');
        expect(doc.root.namespace).toBe(NS_A);
        expect(doc.root.prefix).toBeUndefined();
        expect(doc.root.parent).toBeUndefined();

        // xmlns 与 xmlns:b 不出现在 attrs() 中
        expect(doc.root.attrs().map((a) => a.name)).toEqual(['id', 'ref']);
        expect(doc.root.attr('id')).toBe('1');
        expect(doc.root.attr('ref')).toBeUndefined();
        expect(doc.root.attr('ref', NS_B)).toBe('r1');

        const allItems = doc.root.childrenNamed('item');
        expect(allItems).toHaveLength(2);
        expect(doc.root.childrenNamed('item', NS_A)).toHaveLength(1);
        expect(doc.root.childrenNamed('item', NS_B)).toHaveLength(1);

        const bItem = doc.root.child('item', NS_B);
        expect(bItem?.prefix).toBe('b');
        expect(bItem?.parent).toBe(doc.root);
        expect(bItem?.attr('code')).toBe('y');
        expect(bItem?.attr('flag', NS_B)).toBe('true');

        const visited: string[] = [];
        doc.root.forEachChild((child) => {
            visited.push(child.name);
        });
        expect(visited).toEqual(['item', 'item']);
    });

    it('preserves exact rawStr slices and character ranges', () => {
        const xml = `<root>
    <row r="1"><c r="A1"><v>42</v></c></row>
    <empty a="1"/>
</root>`;

        const doc = XmlDocument.parse(xml);
        const cell = doc.findFirst('c');
        expect(cell?.rawStr()).toBe('<c r="A1"><v>42</v></c>');
        expect(cell?.range).toEqual({ start: 22, end: 45 });

        const empty = doc.findFirst('empty');
        expect(empty?.rawStr()).toBe('<empty a="1"/>');
        expect(empty?.range).toEqual({ start: 56, end: 70 });

        expect(doc.root.rawStr()).toBe(xml);
    });

    it('preserves whitespace, decodes entities and CDATA, and collects text in document order', () => {
        const xml = `<p><r><t xml:space="preserve"> Hi </t></r><r><t>A &amp; <![CDATA[<B>]]></t></r></p>`;
        const doc = XmlDocument.parse(xml);

        const firstT = doc.findFirst('t');
        expect(firstT?.attr('space', XML_NS)).toBe('preserve');
        expect(firstT?.text()).toBe(' Hi ');
        expect(doc.root.collectText()).toBe(' Hi A & <B>');
    });

    it('supports explicit no-namespace filtering via empty string', () => {
        const xml = `<root xmlns="${NS_A}"><child/><plain xmlns=""/></root>`;
        const doc = XmlDocument.parse(xml);

        expect(doc.root.child('child', '')).toBeUndefined();
        expect(doc.root.child('plain', '')?.name).toBe('plain');
        expect(doc.descendants(undefined, '')).toHaveLength(1);
    });

    it('handles UTF-8 BOM and throws typed XmlError on invalid inputs', () => {
        const bomBytes = new Uint8Array([0xef, 0xbb, 0xbf, ...Buffer.from('<ok/>')]);
        const doc = XmlDocument.parseBytes(bomBytes);
        expect(doc.root.name).toBe('ok');

        try {
            XmlDocument.parseBytes(new Uint8Array([0xff, 0xfe]));
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(XmlError);
            expect((err as XmlError).code).toBe('INVALID_UTF8');
        }

        try {
            XmlDocument.parse('<root>\n    <bad a="1" a="2"/>\n</root>');
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(XmlError);
            expect((err as XmlError).code).toBe('MALFORMED_XML');
            expect((err as XmlError).pos?.line).toBe(2);
        }

        try {
            XmlDocument.parse('   ');
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(XmlError);
            expect((err as XmlError).code).toBe('EMPTY_DOCUMENT');
        }
    });

    it('resolves in-scope namespace URIs across inheritance, shadowing, default undeclaration, and built-in prefixes', () => {
        const doc = XmlDocument.parse(
            `<root xmlns="urn:def" xmlns:a="urn:a1">
                <child xmlns="" xmlns:a="urn:a2" xmlns:b="urn:b">
                    <grand/>
                </child>
                <sibling/>
            </root>`,
        );
        const root = doc.root;
        const child = root.child('child', '');
        const grand = child?.child('grand', '');
        const sibling = root.child('sibling', 'urn:def');

        expect(root.resolveNamespace('')).toBe('urn:def');
        expect(root.resolveNamespace('a')).toBe('urn:a1');
        expect(root.resolveNamespace('b')).toBeUndefined();
        expect(root.resolveNamespace('xml')).toBe('http://www.w3.org/XML/1998/namespace');
        expect(root.resolveNamespace('xmlns')).toBe('http://www.w3.org/2000/xmlns/');
        expect(root.resolveNamespace('toString')).toBeUndefined();
        expect(root.resolveNamespace('__proto__')).toBeUndefined();

        expect(child?.resolveNamespace('')).toBeUndefined();
        expect(child?.resolveNamespace('a')).toBe('urn:a2');
        expect(child?.resolveNamespace('b')).toBe('urn:b');

        expect(grand?.resolveNamespace('')).toBeUndefined();
        expect(grand?.resolveNamespace('a')).toBe('urn:a2');
        expect(grand?.resolveNamespace('b')).toBe('urn:b');

        expect(sibling?.resolveNamespace('')).toBe('urn:def');
        expect(sibling?.resolveNamespace('a')).toBe('urn:a1');
        expect(sibling?.resolveNamespace('b')).toBeUndefined();
    });
});
