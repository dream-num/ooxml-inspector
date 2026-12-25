import {
    DrawingMlError,
    type PartDiagnostic,
    PartStore,
    type ThemePart,
    parseThemePart,
} from '@ooxml-inspector/drawingml';
import {
    type CoreProperties,
    type OpenPackageOptions,
    type Package,
    type Part,
    openPackage,
} from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import {
    OFFICE_DOCUMENT_REL_TYPE,
    OFFICE_DOCUMENT_STRICT_REL_TYPE,
    type XmlPartModel,
} from '../../common/namespace.js';
import { DocxError } from '../../errors.js';
import { parseDocumentPart } from '../../parts/document/index.js';
import type { DocumentPart } from '../../parts/document/model.js';
import { parseFooterPart, parseHeaderPart } from '../../parts/header-footer/index.js';
import type { FooterPart, HeaderPart } from '../../parts/header-footer/model.js';
import { parseNumberingPart } from '../../parts/numbering/index.js';
import type { NumberingPart } from '../../parts/numbering/model.js';
import { parseSettingsPart } from '../../parts/settings/index.js';
import type { SettingsPart } from '../../parts/settings/model.js';
import { parseStylesPart } from '../../parts/styles/index.js';
import type { StylesPart } from '../../parts/styles/model.js';

/**
 * {@link openDocument} 与 {@link FDocument.open} 的 OPC 打开选项。
 * @public
 */
export type OpenDocumentOptions = OpenPackageOptions;

/**
 * 文档级 Part Model 下钻入口。
 * @public
 */
export interface DocumentParts {
    readonly document: DocumentPart;
    /** 按主文档关系加载样式定义，未声明时返回 undefined。 */
    styles(): StylesPart | undefined;
    /** 按主文档关系加载编号定义与实例，未声明时返回 undefined。 */
    numbering(): NumberingPart | undefined;
    /** 按主文档关系加载文档设置，未声明时返回 undefined。 */
    settings(): SettingsPart | undefined;
    /** 按主文档关系标识加载页眉，不推导页别或节间继承。 */
    header(rId: string): HeaderPart;
    /** 按主文档关系标识加载页脚，不推导页别或节间继承。 */
    footer(rId: string): FooterPart;
    /** 按主文档关系加载主题，未声明时返回 undefined，关系或主题非法时抛出 DrawingMlError。 */
    theme(): ThemePart | undefined;
    /** 按包根关系读取核心属性，未声明时返回 undefined。 */
    coreProperties(): CoreProperties | undefined;
}

function resolveDocumentPart(pkg: Package): Part {
    const rel = pkg
        .relationships()
        .find(
            ({ type }) =>
                type === OFFICE_DOCUMENT_REL_TYPE || type === OFFICE_DOCUMENT_STRICT_REL_TYPE,
        );
    if (rel === undefined) {
        throw new DocxError(
            'MISSING_DOCUMENT',
            'Missing officeDocument relationship in package root',
        );
    }
    const path = pkg.resolveRelTarget(rel.id);
    if (path === undefined) {
        throw new DocxError('MISSING_DOCUMENT', `External officeDocument relationship ${rel.id}`);
    }
    const part = pkg.part(path);
    if (part === undefined) {
        throw new DocxError(
            'MISSING_DOCUMENT',
            `Missing document part ${path} referenced by ${rel.id}`,
            { path },
        );
    }
    return part;
}

type SingleRelError = 'INVALID_STYLES' | 'INVALID_NUMBERING' | 'INVALID_SETTINGS' | 'INVALID_THEME';
type RelatedError = SingleRelError | 'INVALID_HEADER' | 'INVALID_FOOTER';

function relationshipError(code: RelatedError, message: string, path: string) {
    return code === 'INVALID_THEME'
        ? new DrawingMlError(code, message, { path })
        : new DocxError(code, message, { path });
}

/**
 * Word 文档只读门面。打开时定位并解析主文档。
 * @public
 */
export class FDocument {
    readonly parts: DocumentParts;
    readonly rawPackage: Package;
    readonly rawPart: Part;
    private readonly store = new PartStore();

    private constructor(pkg: Package) {
        this.rawPackage = pkg;
        this.rawPart = resolveDocumentPart(pkg);
        const { document, relNs } = this.store.loadWith(
            this.rawPart,
            parseDocumentPart,
            (result) => result.document,
        );
        this.parts = {
            document,
            styles: this.singlePart(`${relNs}/styles`, 'INVALID_STYLES', parseStylesPart),
            numbering: this.singlePart(
                `${relNs}/numbering`,
                'INVALID_NUMBERING',
                parseNumberingPart,
            ),
            settings: this.singlePart(`${relNs}/settings`, 'INVALID_SETTINGS', parseSettingsPart),
            header: (rId) =>
                this.store.load(
                    this.resolvePart(rId, `${relNs}/header`, 'INVALID_HEADER'),
                    parseHeaderPart,
                ),
            footer: (rId) =>
                this.store.load(
                    this.resolvePart(rId, `${relNs}/footer`, 'INVALID_FOOTER'),
                    parseFooterPart,
                ),
            theme: this.singlePart(`${relNs}/theme`, 'INVALID_THEME', parseThemePart),
            coreProperties: () => pkg.coreProperties(),
        };
    }

    private resolvePart(rId: string, type: string, code: RelatedError): Part {
        const rel = this.rawPart.relationship(rId);
        const path = rel?.type === type ? this.rawPart.resolveRelTarget(rId) : undefined;
        if (path === undefined)
            throw relationshipError(
                code,
                `Expected internal relationship ${rId} of type ${type}`,
                this.rawPart.path,
            );
        const part = this.rawPackage.part(path);
        if (part === undefined)
            throw relationshipError(code, `Missing part ${path} referenced by ${rId}`, path);
        return part;
    }

    /** 仅在关系检查和解析成功后缓存结果，包括没有该关系的情况。 */
    private singlePart<T extends XmlPartModel>(
        type: string,
        code: SingleRelError,
        parse: (part: Part) => T,
    ): () => T | undefined {
        let loaded = false;
        let cached: T | undefined;
        return () => {
            if (loaded) return cached;
            const matches = this.rawPart.relationships().filter((rel) => rel.type === type);
            if (matches.length > 1)
                throw relationshipError(
                    code,
                    `Duplicate relationships of type ${type}`,
                    this.rawPart.path,
                );
            const [rel] = matches;
            if (rel) cached = this.store.load(this.resolvePart(rel.id, type, code), parse);
            loaded = true;
            return cached;
        };
    }

    static open(bytes: Uint8Array, options?: OpenDocumentOptions): FDocument {
        return new FDocument(openPackage(bytes, options));
    }

    /** 只聚合已加载 Part 的诊断。 */
    diagnostics(): readonly PartDiagnostic[] {
        return this.store.diagnostics();
    }

    /** 与主文档 Part 共享按需解析的 XML Tree。 */
    xmlDocument(): XmlDocument {
        return this.parts.document.xmlDocument();
    }
}

/**
 * 从 OPC 包字节打开 Word 文档。
 * @public
 */
export function openDocument(bytes: Uint8Array, options?: OpenDocumentOptions): FDocument {
    return FDocument.open(bytes, options);
}
