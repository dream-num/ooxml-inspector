export type {
    ChartAxis,
    ChartAxisBase,
    ChartAxisScaling,
    ChartBuiltInUnit,
    ChartDisplayUnits,
    ChartDisplayUnitsLabel,
} from './chart/axes.js';
export type {
    ChartAxDataSource,
    ChartDataLabel,
    ChartDataLabelPos,
    ChartDataLabels,
    ChartDataPoint,
    ChartErrorBars,
    ChartMarker,
    ChartMarkerStyle,
    ChartMultiLvlStrData,
    ChartMultiLvlStrRef,
    ChartNumData,
    ChartNumDataSource,
    ChartNumRef,
    ChartNumVal,
    ChartSerTx,
    ChartStrData,
    ChartStrRef,
    ChartStrVal,
    ChartTitle,
    ChartTrendline,
    ChartTrendlineLabel,
    ChartTx,
} from './chart/data.js';
export type {
    ChartDataLabelsExtension,
    ChartDataLabelsExtensionChild,
} from './chart/data-labels-extensions.js';
export type { ChartExtension, ChartDataDisplayOptions16Extension } from './chart/extensions.js';
export { parseChartStylePart } from './chart-style.js';
export type {
    ChartStyleColor,
    ChartStyleEntry,
    ChartStyleMarkerLayout,
    ChartStylePart,
    ChartStyleReference,
} from './chart-style.js';
export { parseChartColorStylePart } from './chart-color-style.js';
export type { ChartColorStylePart, ChartColorStyleVariation } from './chart-color-style.js';
export type {
    DiagramLayoutExtension,
    DiagramLayoutShapeExtension,
    DiagramAutoBulletNode,
} from './diagram/layout-extensions.js';
export { parseDiagramLayoutPart } from './diagram/layout.js';
export type {
    DiagramDouble,
    DiagramConstraint,
    DiagramRule,
    DiagramAlgorithm,
    DiagramLayoutShape,
    DiagramLayoutEntry,
    DiagramCondition,
    DiagramLayoutNode,
    DiagramSampleData,
    DiagramLayoutPart,
} from './diagram/layout-types.js';
export { parseDiagramColorsPart } from './diagram/colors.js';
export type { DiagramColorLabel, DiagramColorList, DiagramColorsPart } from './diagram/colors.js';
export type { DiagramCategory, DiagramDescription } from './diagram/definitions.js';
export { parseDiagramQuickStylePart } from './diagram/quick-style.js';
export type { DiagramQuickStylePart, DiagramStyleLabel } from './diagram/quick-style.js';
export { parseDiagramDrawingPart } from './diagram/drawing.js';
export type {
    DiagramDrawingPart,
    DiagramDrawingAlternateContent,
    DiagramDrawingObject,
    DiagramDrawingGroup,
    DiagramDrawingShape,
} from './diagram/drawing.js';
export { parseDiagramDataPart } from './diagram/data.js';
export type {
    DiagramConnection,
    DiagramDataModel,
    DiagramDataModelExtension,
    DiagramDataPart,
    DiagramPoint,
} from './diagram/data.js';
export type {
    DiagramLayoutVariables,
    DiagramModelId,
    DiagramPointProperties,
} from './diagram/properties.js';
export {
    parseChartDrawingPart,
    type ChartDrawingMarker,
    type ChartDrawingShape,
    type ChartDrawingObject,
    type ChartDrawingAnchor,
    type ChartDrawingAlternatives,
    type ChartDrawingAnchorEntry,
    type ChartDrawingPart,
} from './chart/drawing.js';
export { parseChartPart } from './chart/index.js';
export type {
    Chart,
    ChartDataTable,
    ChartExternalData,
    ChartHeaderFooter,
    ChartLegend,
    ChartLegendEntry,
    ChartPageMargins,
    ChartPageSetup,
    ChartPart,
    ChartPivotFormat,
    ChartPivotSource,
    ChartSpaceExtension,
    ChartPlotArea,
    ChartPrintSettings,
    ChartProtection,
    ChartView3D,
} from './chart/index.js';
export type {
    ChartAreaSeries,
    ChartBandFormat,
    ChartBarSeries,
    ChartBarPlotExtension,
    ChartFilteredBarSeries,
    ChartBubbleSeries,
    ChartLineSeries,
    ChartPieSeries,
    ChartPlot,
    ChartRadarSeries,
    ChartScatterSeries,
    ChartSeriesBase,
    ChartSurfaceSeries,
    ChartUpDownBar,
    ChartUpDownBars,
} from './chart/series.js';
export type {
    ChartFilteredReferenceExtension,
    ChartFilteredCategory,
    ChartFilteredValues,
    ChartFilteredSerTx,
    ChartSeriesFilterExtension,
} from './chart/filtered-data.js';
export type { ChartPointExtension, ChartUniqueIdExtension } from './chart/point-extensions.js';
export type {
    ChartInvertSolidFillExtension,
    ChartSeriesExtension,
} from './chart/series-extensions.js';
export type {
    ChartStyleAlternativeChoice,
    ChartStyleAlternativeFallback,
    ChartStyleAlternatives,
} from './chart/style-alternatives.js';
export type { ChartPictureOptions, ChartSurface } from './chart/surface.js';
export type {
    ChartLayout,
    ChartLines,
    ChartManualLayout,
    ChartNumFmt,
} from './chart/values.js';
export {
    EMPTY_DIAGNOSTICS,
    PartParseContext,
    collectPartDiagnostics,
    finalizeDiagnostics,
} from './common/diagnostics.js';
export type { PartDiagnostic, PartDiagnosticCode } from './common/diagnostics.js';
export { PartStore } from './common/part-store.js';
export type { DiagnosticPart } from './common/part-store.js';
export { readDrawingExtLst } from './common/ext-lst.js';
export type { DrawingExtension, UnknownDrawingExtension } from './common/ext-lst.js';
export {
    DRAWINGML_DIAGRAM_NS,
    DRAWINGML_DIAGRAM_STRICT_NS,
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
} from './common/namespace.js';
export type { DrawingMlPartModel } from './common/namespace.js';
export { DrawingMlError } from './errors.js';
export type { DrawingMlErrorCode, DrawingMlErrorOptions } from './errors.js';
export { isDrawingColorTag, readDrawingColor, readDrawingColorElement } from './main/color.js';
export type {
    DrawingBlip,
    DrawingBlipExtension,
    DrawingUseLocalDpiExtension,
    DrawingSvgBlipExtension,
} from './main/blip.js';
export type { DrawingBlipEffect, DrawingBlur, DrawingFillOverlay } from './main/blip-effects.js';
export type {
    DrawingColor,
    DrawingColorTransform,
    SchemeColorVal,
    SystemColorVal,
} from './main/color.js';
export type {
    DrawingEffectList,
    DrawingEffectContainer,
    DrawingEffectNode,
    DrawingGlow,
    DrawingInnerShadow,
    DrawingReflection,
    DrawingOuterShadow,
    DrawingPresetShadow,
    DrawingSoftEdge,
} from './main/effects.js';
export {
    parseDrawingCoordinate,
    parseDrawingCoordinate32,
    parsePositiveFixedPercentage,
    parseDrawingPercentage,
    parsePositivePercentage,
    parseFixedPercentage,
    parsePositiveCoordinate,
    readDrawingGroupTransform2D,
    readDrawingPoint2D,
    readDrawingRelativeRect,
    readDrawingScale2D,
    readDrawingSize2D,
    readDrawingTransform2D,
} from './main/geometry.js';
export type {
    DrawingCoordinate,
    DrawingGroupTransform2D,
    DrawingPoint2D,
    DrawingRelativeRect,
    DrawingRatio,
    DrawingScale2D,
    DrawingSize2D,
    DrawingTransform2D,
} from './main/geometry.js';
export {
    readDrawingNonVisualShapeProps,
    readDrawingNonVisualPictureProps,
    readDrawingNonVisualConnectorProps,
    readDrawingNonVisualGraphicFrameProps,
    readDrawingNonVisualGroupShapeProps,
} from './main/non-visual-locks.js';
export type {
    DrawingConnection,
    DrawingNonVisualShapeProps,
    DrawingShapeLocks,
    DrawingNonVisualPictureProps,
    DrawingPictureLocks,
    DrawingNonVisualConnectorProps,
    DrawingConnectorLocks,
    DrawingNonVisualGraphicFrameProps,
    DrawingGraphicFrameLocks,
    DrawingNonVisualGroupShapeProps,
    DrawingGroupShapeLocks,
} from './main/non-visual-locks.js';
export type {
    DrawingBackdrop,
    DrawingCamera,
    DrawingLightRig,
    DrawingPoint3D,
    DrawingScene3D,
    DrawingSphereCoords,
    DrawingVector3D,
} from './main/scene3d.js';
export type { DrawingBevel, DrawingShape3D } from './main/shape3d.js';
export type {
    DrawingAdjPoint2D,
    DrawingAdjustHandle,
    DrawingConnectionSite,
    DrawingCustomGeometry,
    DrawingGeomGuide,
    DrawingPath2D,
    DrawingPathCommand,
    DrawingPresetGeometry,
} from './main/shape-geometry.js';
export { readDrawingAnimationBuild, type DrawingAnimationBuild } from './main/animation-build.js';
export {
    readDrawingMedia,
    type DrawingMedia,
    type DrawingAudioCdTime,
    type DrawingEmbeddedWavAudioFile,
} from './main/media.js';
export type { DrawingHyperlink } from './main/hyperlink.js';
export { readNonVisualDrawingProps } from './main/non-visual.js';
export type {
    DrawingCreationIdExtension,
    DrawingNonVisualExtension,
    DrawingNonVisualProps,
} from './main/non-visual.js';
export {
    isDrawingFillTag,
    readDrawingBlipFill,
    readDrawingEffectList,
    readDrawingFill,
    readDrawingGroupShapeProperties,
    readDrawingLineProperties,
    readDrawingShapeProperties,
} from './main/shape-props.js';
export type {
    DrawingBlipFill,
    DrawingDashStop,
    DrawingFill,
    DrawingGradientShade,
    DrawingGradientStop,
    DrawingGroupShapeProperties,
    DrawingLineDash,
    DrawingLineJoin,
    DrawingLineEndProperties,
    DrawingLineProperties,
    DrawingShapeProperties,
    DrawingShapePropertiesExtension,
    DrawingStretchInfo,
    DrawingTileInfo,
} from './main/shape-props.js';
export { readDrawingShapeStyle } from './main/shape-style.js';
export type {
    DrawingFontReference,
    DrawingShapeStyle,
    DrawingStyleMatrixReference,
} from './main/shape-style.js';
export { readBodyPr as readDrawingTextBodyPr } from './main/text-body-properties.js';
export type {
    DrawingPresetTextWarp,
    DrawingTextAutofit,
    DrawingTextBodyPr,
} from './main/text-body-properties.js';
export {
    drawingTextBodyToPlainText,
    readDrawingTextBody,
    readDrawingTextListStyle,
} from './main/text-body.js';
export type {
    DrawingTextBody,
    DrawingTextListStyle,
    DrawingTextParagraph,
    DrawingTextParagraphPr,
    DrawingTextRun,
    DrawingTextRunPr,
    DrawingTextUnderlineFill,
    DrawingTextUnderlineLine,
    DrawingTextSpacing,
    DrawingTextTabStop,
} from './main/text-body.js';
export type {
    DrawingTextAutonumberScheme,
    DrawingTextBullet,
    DrawingTextBulletColor,
    DrawingTextBulletFont,
    DrawingTextBulletSize,
} from './main/text-bullet.js';
export { readDrawingTextFontAttributes, type DrawingTextFont } from './main/text-font.js';
export type { ThemeObjectDefaults, ThemeDefaultShapeDefinition } from './main/theme-defaults.js';
export { parseThemeOverridePart, parseThemePart } from './main/theme.js';
export type {
    ColorMapping,
    ColorScheme,
    ColorSchemeIndex,
    CustomColor,
    ExtraColorScheme,
    FontCollection,
    SupplementalFont,
    ThemeEffectStyle,
    ThemeElements,
    ThemeFont,
    ThemeFontScheme,
    ThemeFormatScheme,
    ThemeOverridePart,
    ThemePart,
} from './main/theme.js';
export type { ThemeExtension, ThemeFamilyExtension } from './main/theme-extensions.js';
export { DRAWINGML_CHART_EX_NS } from './chart-ex/reader.js';
export { parseChartExPart } from './chart-ex/index.js';
export type {
    ChartExPart,
    ChartExChart,
    ChartExSeries,
    ChartExDataPoint,
    ChartExPlotSurface,
    ChartExPosition,
    ChartExAxisId,
} from './chart-ex/index.js';
export type {
    ChartExChartData,
    ChartExDashboard,
    ChartExDimension,
    ChartExFormula,
    ChartExLevel,
    ChartExText,
} from './chart-ex/data.js';
export type {
    ChartExLayoutProperties,
    ChartExBinning,
    ChartExBinValue,
} from './chart-ex/layout.js';
export type {
    ChartExDataLabelProperties,
    ChartExDataLabel,
    ChartExDataLabels,
} from './chart-ex/data-labels.js';
export type {
    ChartExAxis,
    ChartExScaling,
    ChartExAxisText,
    ChartExAxisTitle,
    ChartExAxisUnits,
    ChartExGridlines,
    ChartExTickMarks,
} from './chart-ex/axis.js';
export { readDrawingTable } from './main/table.js';
export type {
    DrawingTable,
    DrawingTableProperties,
    DrawingTableColumn,
    DrawingTableColumnExtension,
    DrawingTableRow,
    DrawingTableRowExtension,
    DrawingTableCell,
    DrawingTableCellProperties,
} from './main/table.js';
export { parseTableStylesPart } from './main/table-styles.js';
export type {
    TableStylesPart,
    DrawingTableStyle,
    DrawingTablePartStyle,
    DrawingTableBackgroundStyle,
    DrawingTableStyleTextStyle,
    DrawingTableStyleCellStyle,
    DrawingTableCellBorderStyle,
    DrawingTableLineStyle,
} from './main/table-styles.js';
export {
    readDrawingAnimationTarget,
    type DrawingAnimationTarget,
} from './main/animation-target.js';
