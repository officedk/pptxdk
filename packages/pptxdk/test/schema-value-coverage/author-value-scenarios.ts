import { audioMechanismVerifications } from "../acceptance/capabilities/audio/test/mechanisms.ts";
import { layoutBlockFlexPositiveScenario } from "../acceptance/capabilities/box/test/scenarios-layout-block-flex.ts";
import { layoutGridPositiveScenario } from "../acceptance/capabilities/box/test/scenarios-layout-grid.ts";
import {
  boxPositiveScenario,
  boxRejectionScenario,
} from "../acceptance/capabilities/box/test/scenarios.ts";
import { chartEmptyDataScenario } from "../acceptance/capabilities/chart/test/empty-data-scenario.ts";
import { chartImportIntegrityScenario } from "../acceptance/capabilities/chart/test/import-integrity-scenario.ts";
import {
  analysisScenario,
  bubbleScenario,
  calendarScenario,
  chartBarPieScatterRoundtripScenario,
  chartComboRoundtripScenario,
  chartDoughnutRoundtripScenario,
  chartPlaceholderRoundtripScenario,
  chartPresentationRoundtripScenario,
} from "../acceptance/capabilities/chart/test/mechanisms.ts";
import { ofPieScenario } from "../acceptance/capabilities/chart/test/of-pie-scenario.tsx";
import { radarScenario } from "../acceptance/capabilities/chart/test/radar-scenario.tsx";
import {
  chartAxesAndCompactScenario,
  chartBarColumnVariantsScenario,
  chartComboDualAxesScenario,
  chartDiscreteParityEdgeCasesScenario,
  chartLineAreaParityScenario,
  chartPieDoughnutAndLabelsParityScenario,
  chartPositiveScenario,
  chartRejectionScenario,
  chartScatterParityScenario,
  chartTrendlinesAndErrorBarsParityScenario,
} from "../acceptance/capabilities/chart/test/scenarios.ts";
import { chartSchemaVocabularyScenario } from "../acceptance/capabilities/chart/test/schema-vocabulary-scenario.ts";
import { stockScenario } from "../acceptance/capabilities/chart/test/stock-scenario.tsx";
import { commentRoundtripScenario } from "../acceptance/capabilities/comment/test/mechanisms.tsx";
import {
  groupPositiveScenario,
  groupRejectionScenario,
} from "../acceptance/capabilities/group/test/scenarios.ts";
import {
  imageRoundtripScenario,
  picturePlaceholderRoundtripScenario,
} from "../acceptance/capabilities/image/test/mechanisms.ts";
import {
  imageMasksAndEffectsScenario,
  imagePositiveScenario,
  imageRejectionScenario,
  imageSizingSoftBorderAndLinkScenario,
} from "../acceptance/capabilities/image/test/scenarios.ts";
import { connectorLineRoundtripScenario } from "../acceptance/capabilities/line/test/mechanisms.ts";
import { mastersAuthorValueScenario } from "../acceptance/capabilities/masters/test/author-value-mechanisms.ts";
import { footerAuthorValueScenarios } from "../acceptance/capabilities/masters/test/footer-author-value-scenarios.ts";
import {
  footerBodyInheritanceScenario,
  footerCapabilityOwnershipScenario,
  footerPlaceholderScenario,
} from "../acceptance/capabilities/masters/test/footer-mechanisms.ts";
import {
  masterLayoutOwnershipScenario,
  layoutInheritanceOverrideScenario,
} from "../acceptance/capabilities/masters/test/master-layout-mechanisms.ts";
import { printHeaderFooterScenario } from "../acceptance/capabilities/masters/test/print-footer-mechanism.ts";
import { masterSharedCanvasScenario } from "../acceptance/capabilities/masters/test/shared-canvas-mechanisms.ts";
import { themeGradientScenario } from "../acceptance/capabilities/masters/test/theme-gradient-mechanisms.ts";
import { nativeThemesRoundtripScenario } from "../acceptance/capabilities/masters/test/theme-mechanisms.ts";
import { motionRoundtripScenario } from "../acceptance/capabilities/motion/test/mechanisms.ts";
import {
  motionPositiveScenario,
  motionVariantsScenario,
} from "../acceptance/capabilities/motion/test/scenarios.ts";
import { notesAndSectionsRoundtripScenario } from "../acceptance/capabilities/notes/test/mechanisms.ts";
import {
  notesPositiveScenario,
  notesPreviewIsolationScenario,
} from "../acceptance/capabilities/notes/test/scenarios.ts";
import { placeholderAuthorValueScenario } from "../acceptance/capabilities/placeholder/test/author-value-scenario.ts";
import { contentPlaceholderRoundtripScenario } from "../acceptance/capabilities/placeholder/test/mechanisms.ts";
import { shapeAndGroupRoundtripScenario } from "../acceptance/capabilities/shape/test/mechanisms.ts";
import {
  shapePositiveScenario,
  shapePresetCatalogScenario,
  shapeRejectionScenario,
  shapeShadedFillsAndPathsScenario,
  shapeTextParityScenario,
} from "../acceptance/capabilities/shape/test/scenarios.ts";
import { chartNestedVocabularyScenario } from "../acceptance/capabilities/shared/chart-nested-vocabulary-scenario.ts";
import { buildMediaGeometryScenario } from "../acceptance/capabilities/shared/media-geometry-scenario.ts";
import { motionVocabularyScenario } from "../acceptance/capabilities/shared/motion-vocabulary-scenario.ts";
import { buildStyleVocabularyScenario } from "../acceptance/capabilities/shared/style-vocabulary-scenario.ts";
import {
  deckDefaultStyleScenarios,
  textStylesVocabularyScenario,
} from "../acceptance/capabilities/shared/text-styles-vocabulary-scenario.ts";
import { themeVocabularyScenario } from "../acceptance/capabilities/shared/theme-vocabulary-scenario.ts";
import { slideBackgroundMechanismsScenario } from "../acceptance/capabilities/slide-background/test/mechanisms.ts";
import {
  slideBackgroundPositiveScenario,
  slideBackgroundRejectionScenario,
} from "../acceptance/capabilities/slide-background/test/scenarios.ts";
import {
  tablePlaceholderRoundtripScenario,
  tableRoundtripScenario,
} from "../acceptance/capabilities/table/test/mechanisms.ts";
import {
  tablePositiveScenario,
  tableRejectionScenario,
  tableRichTextBordersAndOversetScenario,
} from "../acceptance/capabilities/table/test/scenarios.ts";
import { textAuthorValueScenario } from "../acceptance/capabilities/text/test/author-value-scenario.tsx";
import {
  dynamicDateRoundtripScenario,
  embeddedFontRoundtripScenario,
  textBoxRoundtripScenario,
  textFieldSlideNumRoundtripScenario,
  textPlaceholderRoundtripScenario,
} from "../acceptance/capabilities/text/test/mechanisms.ts";
import {
  textDualScriptScenario,
  textPositiveScenario,
  textProportionalLineHeightAndSupSubScenario,
  textRejectionScenario,
  textRtlListsAndFillsScenario,
} from "../acceptance/capabilities/text/test/scenarios.ts";
import { transitionRoundtripScenario } from "../acceptance/capabilities/transition/test/mechanisms.ts";
import {
  transitionBaselineVariantsScenario,
  transitionPositiveScenario,
  transitionValueVariantsScenario,
} from "../acceptance/capabilities/transition/test/scenarios.ts";
import { videoMechanismVerifications } from "../acceptance/capabilities/video/test/mechanisms.ts";
import type { AuthorValueScenarioRegistry } from "./author-value-coverage.ts";

/**
 * Capability scenarios whose JSX and imperative documents feed author value coverage.
 * The registry is a complete record over the official capability names, so adding a capability
 * without scenarios fails type checking and every declared schema value is checked by default.
 */
export const authorValueScenarios: AuthorValueScenarioRegistry = {
  audio: [
    audioMechanismVerifications.audio.scenario,
    buildStyleVocabularyScenario("audio"),
  ],
  box: [
    boxPositiveScenario,
    boxRejectionScenario,
    layoutBlockFlexPositiveScenario,
    layoutGridPositiveScenario,
    buildStyleVocabularyScenario("box"),
  ],
  chart: [
    chartPositiveScenario,
    chartAxesAndCompactScenario,
    chartBarColumnVariantsScenario,
    chartLineAreaParityScenario,
    chartScatterParityScenario,
    chartComboDualAxesScenario,
    chartPieDoughnutAndLabelsParityScenario,
    chartTrendlinesAndErrorBarsParityScenario,
    chartDiscreteParityEdgeCasesScenario,
    chartRejectionScenario,
    chartComboRoundtripScenario,
    chartBarPieScatterRoundtripScenario,
    chartDoughnutRoundtripScenario,
    chartPlaceholderRoundtripScenario,
    chartPresentationRoundtripScenario,
    bubbleScenario,
    calendarScenario,
    analysisScenario,
    stockScenario,
    ofPieScenario,
    radarScenario,
    chartSchemaVocabularyScenario,
    chartEmptyDataScenario,
    chartImportIntegrityScenario,
    chartNestedVocabularyScenario,
    buildStyleVocabularyScenario("chart"),
  ],
  comment: [commentRoundtripScenario],
  "footer-placeholder": [
    footerPlaceholderScenario,
    footerBodyInheritanceScenario,
    footerCapabilityOwnershipScenario,
    printHeaderFooterScenario,
    ...footerAuthorValueScenarios,
  ],
  group: [
    groupPositiveScenario,
    groupRejectionScenario,
    buildStyleVocabularyScenario("group"),
  ],
  image: [
    imagePositiveScenario,
    imageMasksAndEffectsScenario,
    imageRejectionScenario,
    imageSizingSoftBorderAndLinkScenario,
    imageRoundtripScenario,
    picturePlaceholderRoundtripScenario,
    buildStyleVocabularyScenario("image"),
    buildMediaGeometryScenario("image"),
  ],
  line: [connectorLineRoundtripScenario, buildStyleVocabularyScenario("line")],
  masters: [
    mastersAuthorValueScenario,
    masterLayoutOwnershipScenario,
    layoutInheritanceOverrideScenario,
    masterSharedCanvasScenario,
    nativeThemesRoundtripScenario,
    themeGradientScenario,
    themeVocabularyScenario,
    buildStyleVocabularyScenario("masters"),
  ],
  motion: [
    motionPositiveScenario,
    motionVariantsScenario,
    motionRoundtripScenario,
    motionVocabularyScenario,
  ],
  notes: [
    notesPositiveScenario,
    notesPreviewIsolationScenario,
    notesAndSectionsRoundtripScenario,
    buildStyleVocabularyScenario("notes"),
  ],
  placeholder: [
    placeholderAuthorValueScenario,
    contentPlaceholderRoundtripScenario,
    buildStyleVocabularyScenario("placeholder"),
  ],
  shape: [
    shapePositiveScenario,
    shapePresetCatalogScenario,
    shapeTextParityScenario,
    shapeRejectionScenario,
    shapeShadedFillsAndPathsScenario,
    shapeAndGroupRoundtripScenario,
    buildStyleVocabularyScenario("shape"),
  ],
  "slide-background": [
    slideBackgroundPositiveScenario,
    slideBackgroundRejectionScenario,
    slideBackgroundMechanismsScenario,
    buildStyleVocabularyScenario("slide-background"),
  ],
  table: [
    tablePositiveScenario,
    tableRichTextBordersAndOversetScenario,
    tableRejectionScenario,
    tableRoundtripScenario,
    tablePlaceholderRoundtripScenario,
    buildStyleVocabularyScenario("table"),
  ],
  text: [
    textAuthorValueScenario,
    textStylesVocabularyScenario,
    ...deckDefaultStyleScenarios,
    buildStyleVocabularyScenario("text"),
    textPositiveScenario,
    textRtlListsAndFillsScenario,
    textDualScriptScenario,
    textProportionalLineHeightAndSupSubScenario,
    textRejectionScenario,
    textBoxRoundtripScenario,
    textFieldSlideNumRoundtripScenario,
    dynamicDateRoundtripScenario,
    embeddedFontRoundtripScenario,
    textPlaceholderRoundtripScenario,
  ],
  transition: [
    transitionPositiveScenario,
    transitionBaselineVariantsScenario,
    transitionValueVariantsScenario,
    transitionRoundtripScenario,
    buildStyleVocabularyScenario("transition"),
  ],
  video: [
    videoMechanismVerifications.video.scenario,
    videoMechanismVerifications["video-placeholder"].scenario,
    buildStyleVocabularyScenario("video"),
    buildMediaGeometryScenario("video"),
  ],
};
