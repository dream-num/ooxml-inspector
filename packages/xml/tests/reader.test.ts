import { describe, expect, it } from 'vitest';

import { XmlError, readXml, readXmlBytes } from '../src/index.js';
import type { XmlReader } from '../src/index.js';
import { readXmlWithChunkSize } from '../src/reader.js';

const NS_A = 'urn:example:a';
const NS_B = 'urn:example:b';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

describe('readXml / readXmlBytes (XmlReader)', () => {
    it('reads root, nested children via helper functions, self-closing tags, and auto-skips unconsumed subtrees', () => {
        const xml = `<library xmlns="${NS_A}" xmlns:b="${NS_B}" b:ver="2">
    <book id="1" toString="safe">
        <title xml:space="preserve"> Clean &amp; <![CDATA[<Arch>]]> </title>
        <meta><ignored><deep>skip me</deep></ignored></meta>
    </book>
    <book id="2"/>
    <b:extra flag="1"><nested>ignored</nested></b:extra>
</library>`;

        interface Book {
            id: string;
            toStringAttr: string | undefined;
            title: string;
            spaceAttr: string | undefined;
        }

        function readBook(r: XmlReader, id: string, toStringAttr: string | undefined): Book {
            let title = '';
            let spaceAttr: string | undefined;
            r.readChildren((tag) => {
                if (tag.name === 'title' && tag.namespace === NS_A) {
                    spaceAttr = tag.attr('space', XML_NS);
                    title = r.readText();
                }
            });
            return { id, toStringAttr, title, spaceAttr };
        }

        const result = readXml(xml, (r) => {
            const root = r.readRoot();
            expect(root.name).toBe('library');
            expect(root.namespace).toBe(NS_A);
            expect(root.prefix).toBeUndefined();
            expect(root.isSelfClosing).toBe(false);
            expect(root.attr('ver', NS_B)).toBe('2');
            expect(root.attr('ver')).toBeUndefined();
            expect(root.attr('xmlns')).toBeUndefined();
            expect(root.attrs()).toEqual([
                { name: 'ver', namespace: NS_B, prefix: 'b', value: '2' },
            ]);

            const books: Book[] = [];
            let extraPrefix: string | undefined;
            r.readChildren((tag) => {
                if (tag.name === 'book' && tag.namespace === NS_A) {
                    const id = tag.attr('id') ?? '';
                    const toStringAttr = tag.attr('toString');
                    // Object.prototype 键不应误命中
                    expect(tag.attr('valueOf')).toBeUndefined();
                    books.push(readBook(r, id, toStringAttr));
                    // 嵌套 readChildren 返回后外层 tag 依然完整保留自身字段
                    expect(tag.attr('id')).toBe(id);
                } else if (tag.name === 'extra' && tag.namespace === NS_B) {
                    extraPrefix = tag.prefix;
                    // 不调用任何读取方法，由 readChildren 自动跳过整棵 <b:extra>
                }
            });
            return { books, extraPrefix };
        });

        expect(result.extraPrefix).toBe('b');
        expect(result.books).toEqual([
            {
                id: '1',
                toStringAttr: 'safe',
                title: ' Clean & <Arch> ',
                spaceAttr: 'preserve',
            },
            {
                id: '2',
                toStringAttr: undefined,
                title: '',
                spaceAttr: undefined,
            },
        ]);
    });

    it('distinguishes readText (direct text only) from collectText (all descendants) and supports skipElement', () => {
        const xml = `<root>
    <a>hello<inner>IGNORED</inner> world</a>
    <b>hello<inner> ALL </inner>world</b>
    <c><skipMe><deep/></skipMe><keep>ok</keep></c>
</root>`;

        const parsed = readXml(xml, (r) => {
            r.readRoot();
            let a = '';
            let b = '';
            let c = '';
            r.readChildren((tag) => {
                if (tag.name === 'a') {
                    a = r.readText();
                } else if (tag.name === 'b') {
                    b = r.collectText();
                } else if (tag.name === 'c') {
                    r.readChildren((child) => {
                        if (child.name === 'skipMe') {
                            r.skipElement();
                        } else if (child.name === 'keep') {
                            c = r.readText();
                        }
                    });
                }
            });
            return { a, b, c };
        });

        expect(parsed).toEqual({ a: 'hello world', b: 'hello ALL world', c: 'ok' });
    });

    it('handles tiny chunk boundaries across tags, attributes, CDATA, and UTF-16 surrogate pairs', () => {
        const xml = `<root xmlns="${NS_A}"><item v="😀🚀">前😀中<![CDATA[A&B🚀]]>后</item><empty/></root>`;
        for (const chunkSize of [1, 2, 3, 7, 13]) {
            const out = readXmlWithChunkSize(
                xml,
                (r) => {
                    const root = r.readRoot();
                    expect(root.name).toBe('root');
                    let attrVal: string | undefined;
                    let textVal = '';
                    let sawEmptySelfClosing = false;
                    r.readChildren((tag) => {
                        if (tag.name === 'item') {
                            attrVal = tag.attr('v');
                            textVal = r.readText();
                        } else if (tag.name === 'empty') {
                            sawEmptySelfClosing = tag.isSelfClosing;
                        }
                    });
                    return { attrVal, textVal, sawEmptySelfClosing };
                },
                chunkSize,
            );
            expect(out).toEqual({
                attrVal: '😀🚀',
                textVal: '前😀中A&B🚀后',
                sawEmptySelfClosing: true,
            });
        }
    });

    it('strips UTF-8 BOM, validates UTF-8, checks trailing malformed XML, and rethrows callback errors', () => {
        const bomBytes = new Uint8Array([0xef, 0xbb, 0xbf, ...Buffer.from('<ok>hi</ok>')]);
        const value = readXmlBytes(bomBytes, (r) => {
            expect(r.readRoot().name).toBe('ok');
            return r.readText();
        });
        expect(value).toBe('hi');

        expectXmlError(() => readXmlBytes(new Uint8Array([0xff, 0xfe]), () => {}), 'INVALID_UTF8');
        expectXmlError(() => readXml('   ', () => {}), 'EMPTY_DOCUMENT');
        expectXmlError(() => readXml('<!-- only comment -->', () => {}), 'MALFORMED_XML');

        // 即使回调只读了根元素就提前返回，尾部畸形 XML 依然被排空校验捕获
        expectXmlError(
            () =>
                readXml('<root><ok/><broken></root>', (r) => {
                    r.readRoot();
                }),
            'MALFORMED_XML',
        );

        // 回调抛出的业务异常立即原样透出，且不受 chunk 大小影响（即使同一 chunk 尾部含语法错误）
        class CustomDomainError extends Error {}
        for (const chunkSize of [4, 16384]) {
            expect(() =>
                readXmlWithChunkSize(
                    '<root><broken></root>',
                    (r) => {
                        expect(r.readRoot().name).toBe('root');
                        throw new CustomDomainError('stop early');
                    },
                    chunkSize,
                ),
            ).toThrow(CustomDomainError);
        }

        // 严格遵循 XML 1.0，拒绝 XML 1.1 声明与控制字符
        expectXmlError(
            () => readXml('<?xml version="1.1"?><root/>', (r) => r.readRoot()),
            'MALFORMED_XML',
        );
        expectXmlError(
            () => readXml('<?xml version="1.1"?><root>&#x1;</root>', (r) => r.readRoot()),
            'MALFORMED_XML',
        );

        // 换行后立即 EOF 时列号归一化为 1-based（不返回 0）
        try {
            readXml('<root>\n', (r) => {
                r.readRoot();
            });
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(XmlError);
            expect((err as XmlError).code).toBe('MALFORMED_XML');
            expect((err as XmlError).pos).toEqual({ line: 2, col: 1 });
        }
    });

    it('guards invalid cursor lifecycle and double consumption', () => {
        // readRoot 不可重复调用
        expect(() =>
            readXml('<root/>', (r) => {
                r.readRoot();
                r.readRoot();
            }),
        ).toThrow();

        // 未调用 readRoot 直接读子节点抛错
        expect(() =>
            readXml('<root><a/></root>', (r) => {
                r.readChildren(() => {});
            }),
        ).toThrow();

        // 同一子元素消费完后再重复消费抛错（不可越界吃掉父元素）
        expect(() =>
            readXml('<root><a>1</a><b>2</b></root>', (r) => {
                r.readRoot();
                r.readChildren((tag) => {
                    if (tag.name === 'a') {
                        r.readText();
                        r.skipElement();
                    }
                });
            }),
        ).toThrow();

        // 回调结束后持有已过期 reader 继续调用抛错
        let leaked: XmlReader | undefined;
        readXml('<root/>', (r) => {
            r.readRoot();
            leaked = r;
        });
        expect(() => leaked?.skipElement()).toThrow();
    });
});

function expectXmlError(fn: () => void, code: string): void {
    try {
        fn();
        expect.unreachable(`expected XmlError(${code})`);
    } catch (err) {
        expect(err).toBeInstanceOf(XmlError);
        expect((err as XmlError).code).toBe(code);
    }
}
