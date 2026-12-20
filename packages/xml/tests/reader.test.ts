import v8 from 'node:v8';
import vm from 'node:vm';
import { describe, expect, it } from 'vitest';

import { XmlDocument, XmlError, readXml, readXmlBytes } from '../src/index.js';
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

    it.each([1, 7, 4096])('区分纯文本、空内容和子元素，消费至下一个兄弟元素（分块 %i）', (size) => {
        const xml =
            '<r><a> A&amp;<!--c--><?pi ignored?><![CDATA[B]]> </a><b/><b></b><c>1<x/></c><c>tr<x><y/></x>ue</c><d>2</d></r>';
        const values = readXmlWithChunkSize(
            xml,
            (r) => {
                r.readRoot();
                const result: (string | undefined)[] = [];
                r.readChildren(() => {
                    result.push(r.readSimpleText());
                });
                return result;
            },
            size,
        );
        expect(values).toStrictEqual([' A&B ', '', '', undefined, undefined, '2']);
    });

    it('读取根元素的简单内容后不可重复消费', () => {
        readXmlBytes(new TextEncoder().encode('<r><![CDATA[真]]></r>'), (r) => {
            expect(() => r.readSimpleText()).toThrow(/readSimpleText/);
            r.readRoot();
            expect(r.readSimpleText()).toBe('真');
            expect(() => r.readSimpleText()).toThrow(/readSimpleText/);
        });
    });

    it('遇到子元素后继续消费，当前元素未闭合时在读取期间报错', () => {
        expect(() =>
            readXmlWithChunkSize(
                '<r><child/>tail',
                (r) => {
                    r.readRoot();
                    r.readSimpleText();
                    throw new Error('readSimpleText 未消费至元素结束');
                },
                1,
            ),
        ).toThrowError(expect.objectContaining({ code: 'MALFORMED_XML' }));
    });

    it('遇到子元素后仍检查 XML 良构性', () => {
        expect(() =>
            readXmlWithChunkSize(
                '<r><child/>tail</bad>',
                (r) => {
                    r.readRoot();
                    return r.readSimpleText();
                },
                1,
            ),
        ).toThrowError(expect.objectContaining({ code: 'MALFORMED_XML' }));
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

    function readRootNode(r: XmlReader) {
        r.readRoot();
        return r.readNode();
    }

    it.each([
        ['字符引用', '<v name="&#xFEFF;West">&#xFEFF;</v>'],
        ['字面字符', '<v name="\uFEFFWest">\uFEFF</v>'],
    ])('readNode() 保留文本和属性值开头的 U+FEFF（%s）', (_, xml) => {
        const root = XmlDocument.parse(xml).root;
        expect(root.text()).toBe('\uFEFF');
        expect(root.attr('name')).toBe('\uFEFFWest');
        for (const node of [
            readXml(xml, readRootNode),
            readXmlBytes(Buffer.from(xml), readRootNode),
        ]) {
            expect(node.text()).toBe(root.text());
            expect(node.attr('name')).toBe(root.attr('name'));
            expect(node.rawStr()).toBe(xml);
        }
    });

    it('剥离文档开头的 UTF-8 BOM，保留 readNode() 内容中的 U+FEFF', () => {
        const xml = '<v name="&#xFEFF;West">&#xFEFF;</v>';
        const bytes = new Uint8Array([0xef, 0xbb, 0xbf, ...Buffer.from(xml)]);
        expect(XmlDocument.parseBytes(bytes).source).toBe(xml);
        const node = readXmlBytes(bytes, readRootNode);
        expect(node.rawStr()).toBe(xml);
        expect(node.text()).toBe('\uFEFF');
        expect(node.attr('name')).toBe('\uFEFFWest');
    });

    // saxes 可合并跨块的连续文本，另用 CDATA 确保后续文本单独触发事件。
    it.each(['<v>A', '<v><![CDATA[A]]>'])('readNode() 保留 %s 后下一块开头的 U+FEFF', (prefix) => {
        const xml = `${prefix}\uFEFFB</v>`;
        const node = readXmlWithChunkSize(xml, readRootNode, prefix.length);
        expect(node.text()).toBe('A\uFEFFB');
        expect(node.rawStr()).toBe(xml);
    });

    it('reads a detached XmlNode subtree via readNode() with inherited namespaces and exact rawStr() across chunks', () => {
        const extXml = `<ext uri="{1111}" xmlns:xda="urn:example:xda">
            <xda:props fDynamic="1" b:tag="ok">hello<![CDATA[ & ]]>world</xda:props>
            <selfClosed/>
        </ext>`;
        const xml = `<root xmlns="${NS_A}" xmlns:b="${NS_B}"><before>1</before>${extXml}<after>2</after></root>`;

        for (const chunkSize of [3, 7, 16384]) {
            const result = readXmlWithChunkSize(
                xml,
                (r) => {
                    r.readRoot();
                    let before = '';
                    let extNode: ReturnType<XmlReader['readNode']> | undefined;
                    let after = '';
                    r.readChildren((tag) => {
                        if (tag.name === 'before') {
                            before = r.readText();
                        } else if (tag.name === 'ext') {
                            extNode = r.readNode();
                        } else if (tag.name === 'after') {
                            after = r.readText();
                        }
                    });
                    return { before, extNode, after };
                },
                chunkSize,
            );

            expect(result.before).toBe('1');
            expect(result.after).toBe('2');
            const node = result.extNode;
            expect(node).toBeDefined();
            expect(node?.name).toBe('ext');
            expect(node?.namespace).toBe(NS_A);
            expect(node?.parent).toBeUndefined();
            expect(node?.attr('uri')).toBe('{1111}');
            expect(node?.rawStr()).toBe(extXml);
            expect(node?.range).toEqual({ start: 0, end: extXml.length });

            const props = node?.child('props', 'urn:example:xda');
            expect(props?.prefix).toBe('xda');
            expect(props?.parent).toBe(node);
            expect(props?.attr('fDynamic')).toBe('1');
            expect(props?.attr('tag', NS_B)).toBe('ok');
            expect(props?.text()).toBe('hello & world');
            expect(props?.rawStr()).toBe(
                '<xda:props fDynamic="1" b:tag="ok">hello<![CDATA[ & ]]>world</xda:props>',
            );

            const selfClosed = node?.child('selfClosed', NS_A);
            expect(selfClosed?.rawStr()).toBe('<selfClosed/>');
            expect(node?.resolveNamespace('')).toBe(NS_A);
            expect(node?.resolveNamespace('b')).toBe(NS_B);
            expect(node?.resolveNamespace('xda')).toBe('urn:example:xda');
            expect(props?.resolveNamespace('b')).toBe(NS_B);
            expect(props?.resolveNamespace('xda')).toBe('urn:example:xda');
            expect(selfClosed?.resolveNamespace('')).toBe(NS_A);
            expect(selfClosed?.resolveNamespace('unknown')).toBeUndefined();

            // XmlNode 支持无循环引用的 JSON.stringify 序列化
            const serialized = JSON.parse(JSON.stringify(node)) as {
                name: string;
                raw: string;
                children: Array<{ name: string; text: string }>;
            };
            expect(serialized.name).toBe('ext');
            expect(serialized.raw).toBe(extXml);
            expect(serialized.children[0]?.name).toBe('props');
            expect(serialized.children[0]?.text).toBe('hello & world');
        }

        // readNode() 消费完毕后不可重复消费
        expect(() =>
            readXml('<root><a/></root>', (r) => {
                r.readRoot();
                r.readChildren(() => {
                    r.readNode();
                    r.skipElement();
                });
            }),
        ).toThrow();
    });

    it('detaches readNode() strings from large backing XML documents so GC can reclaim the full source', () => {
        v8.setFlagsFromString('--expose_gc');
        const gc = vm.runInNewContext('gc') as () => void;

        gc();
        gc();
        const baselineHeap = process.memoryUsage().heapUsed;

        function extractSmallNodeFromLargeDoc() {
            const payload = 'x'.repeat(24 * 1024 * 1024);
            const xml = `<root xmlns:ex="urn:very-long-namespace-uri-over-13-chars"><pad>${payload}</pad><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><ex:child>long-text-content-over-13-chars</ex:child></ext></root>`;
            return readXml(xml, (r) => {
                r.readRoot();
                let node: ReturnType<XmlReader['readNode']> | undefined;
                r.readChildren((tag) => {
                    if (tag.name === 'ext') {
                        node = r.readNode();
                    }
                });
                return node;
            });
        }

        const retained = extractSmallNodeFromLargeDoc();
        gc();
        gc();
        const deltaBytes = process.memoryUsage().heapUsed - baselineHeap;

        expect(retained?.attr('uri')).toBe('{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}');
        expect(retained?.resolveNamespace('ex')).toBe('urn:very-long-namespace-uri-over-13-chars');
        expect(retained?.child('child', 'urn:very-long-namespace-uri-over-13-chars')?.text()).toBe(
            'long-text-content-over-13-chars',
        );
        // 若残留 V8 SlicedString 引用，24 MiB 源串会被整块锁在堆中
        expect(deltaBytes).toBeLessThan(12 * 1024 * 1024);
    });

    it('resolves in-scope namespace URIs on XmlStartTag and detached readNode() across chunks', () => {
        const xml = `<root xmlns="urn:def" xmlns:a="urn:a1">
            <child xmlns="" xmlns:a="urn:a2" xmlns:b="urn:b">
                <grand xmlns="urn:g"><inner xmlns=""/></grand>
            </child>
            <sibling/>
        </root>`;

        for (const chunkSize of [5, 16384]) {
            readXmlWithChunkSize(
                xml,
                (r) => {
                    const root = r.readRoot();
                    expect(root.resolveNamespace('')).toBe('urn:def');
                    expect(root.resolveNamespace('a')).toBe('urn:a1');
                    expect(root.resolveNamespace('b')).toBeUndefined();
                    expect(root.resolveNamespace('xml')).toBe(
                        'http://www.w3.org/XML/1998/namespace',
                    );
                    expect(root.resolveNamespace('xmlns')).toBe('http://www.w3.org/2000/xmlns/');
                    expect(root.resolveNamespace('toString')).toBeUndefined();
                    expect(root.resolveNamespace('__proto__')).toBeUndefined();

                    r.readChildren((tag) => {
                        if (tag.name === 'child') {
                            expect(tag.resolveNamespace('')).toBeUndefined();
                            expect(tag.resolveNamespace('a')).toBe('urn:a2');
                            expect(tag.resolveNamespace('b')).toBe('urn:b');

                            const detached = r.readNode();
                            expect(detached.resolveNamespace('')).toBeUndefined();
                            expect(detached.resolveNamespace('a')).toBe('urn:a2');
                            expect(detached.resolveNamespace('b')).toBe('urn:b');

                            const grand = detached.child('grand', 'urn:g');
                            expect(grand?.resolveNamespace('')).toBe('urn:g');
                            expect(grand?.resolveNamespace('a')).toBe('urn:a2');

                            const inner = grand?.child('inner', '');
                            expect(inner?.resolveNamespace('')).toBeUndefined();
                            expect(inner?.resolveNamespace('b')).toBe('urn:b');
                        } else if (tag.name === 'sibling') {
                            expect(tag.resolveNamespace('')).toBe('urn:def');
                            expect(tag.resolveNamespace('a')).toBe('urn:a1');
                            expect(tag.resolveNamespace('b')).toBeUndefined();
                        }
                    });

                    // 嵌套遍历完成后外层 root 标签视图的命名空间作用域不受污染
                    expect(root.resolveNamespace('')).toBe('urn:def');
                    expect(root.resolveNamespace('a')).toBe('urn:a1');
                    expect(root.resolveNamespace('b')).toBeUndefined();
                },
                chunkSize,
            );
        }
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
