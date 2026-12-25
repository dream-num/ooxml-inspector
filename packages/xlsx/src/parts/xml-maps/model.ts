import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/** 工作簿 XML 映射部件的 MapInfo 声明（§18.16.3）。 @public */
export interface XmlMapsPart extends XmlPartModel {
    /** XPath 的命名空间声明原文，允许显式空串。 */
    readonly SelectionNamespaces: string;
    readonly schemas: readonly XmlMapSchema[];
    readonly maps: readonly XmlMap[];
}

/** 附加模式的属性。内嵌模式及混合内容可经所属部件的 xmlDocument() 核查。 @public */
export interface XmlMapSchema {
    readonly ID: string;
    readonly SchemaRef: string | undefined;
    readonly Namespace: string | undefined;
    readonly SchemaLanguage: string | undefined;
}

/** XML 映射声明，保留 Map 的属性大小写（§18.16.2）。 @public */
export interface XmlMap {
    readonly ID: number;
    readonly Name: string;
    readonly RootElement: string;
    readonly SchemaID: string;
    readonly ShowImportExportValidationErrors: boolean;
    readonly AutoFit: boolean;
    readonly Append: boolean;
    readonly PreserveSortAFLayout: boolean;
    readonly PreserveFormat: boolean;
    readonly DataBinding: XmlMapDataBinding | undefined;
}

/** XML 映射的数据绑定。自定义载荷由所属部件的 xmlDocument() 提供。 @public */
export interface XmlMapDataBinding {
    readonly DataBindingName: string | undefined;
    readonly FileBinding: boolean | undefined;
    readonly ConnectionID: number | undefined;
    readonly FileBindingName: string | undefined;
    readonly DataBindingLoadMode: number;
}

/** 工作表单格 XML 表定义部件，按文档顺序保留各项（§18.5.2）。 @public */
export interface SingleXmlCellsPart extends XmlPartModel {
    readonly singleXmlCells: readonly SingleXmlCell[];
}

/** 非重复 XML 元素或属性绑定的单格表。 @public */
export interface SingleXmlCell {
    readonly id: number;
    /** 工作表中的 A1 引用原文。 */
    readonly r: string;
    readonly connectionId: number;
    readonly xmlCellPr: XmlCellPr;
    readonly extLst: readonly UnknownExtension[];
}

/** 单格表的字段声明，id 独立于外层表标识。 @public */
export interface XmlCellPr {
    readonly id: number;
    readonly uniqueName: string | undefined;
    readonly xmlPr: XmlPr;
    readonly extLst: readonly UnknownExtension[];
}

/** 单格表字段的 XML 映射声明（§18.5.2.4）。 @public */
export interface XmlPr {
    readonly mapId: number;
    readonly xpath: string;
    readonly xmlDataType: string;
    readonly extLst: readonly UnknownExtension[];
}
