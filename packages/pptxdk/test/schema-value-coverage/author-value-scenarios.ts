import type { OfficialCapabilityName } from "@officedk/pptxdk/capabilities";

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
import { nativeThemesRoundtripScenario } from "../acceptance/capabilities/masters/test/theme-mechanisms.ts";
import { motionRoundtripScenario } from "../acceptance/capabilities/motion/test/mechanisms.ts";
import {
  motionPositiveScenario,
  motionVariantsScenario,
} from "../acceptance/capabilities/motion/test/scenarios.ts";
import { placeholderAuthorValueScenario } from "../acceptance/capabilities/placeholder/test/author-value-scenario.ts";
import { contentPlaceholderRoundtripScenario } from "../acceptance/capabilities/placeholder/test/mechanisms.ts";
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
import type { AuthorValueScenarioRegistry } from "./author-value-coverage.ts";

/**
 * Capability scenarios whose JSX and imperative documents feed author value coverage.
 *
 * Tasks 07–10 import their capability scenario arrays here while slimming their test area, then
 * append the capability to {@link enabledAuthorValueCapabilities}. An enabled capability whose
 * array stays empty fails the coverage check with one missing entry per schema value.
 */
export const authorValueScenarios: AuthorValueScenarioRegistry = {
  audio: [],
  box: [],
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
  ],
  comment: [],
  "footer-placeholder": [
    footerPlaceholderScenario,
    footerBodyInheritanceScenario,
    footerCapabilityOwnershipScenario,
    printHeaderFooterScenario,
    ...footerAuthorValueScenarios,
  ],
  group: [],
  image: [],
  line: [],
  masters: [
    mastersAuthorValueScenario,
    masterLayoutOwnershipScenario,
    layoutInheritanceOverrideScenario,
    masterSharedCanvasScenario,
    nativeThemesRoundtripScenario,
  ],
  motion: [
    motionPositiveScenario,
    motionVariantsScenario,
    motionRoundtripScenario,
  ],
  notes: [],
  placeholder: [
    placeholderAuthorValueScenario,
    contentPlaceholderRoundtripScenario,
  ],
  shape: [],
  "slide-background": [],
  table: [],
  text: [
    textAuthorValueScenario,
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
  ],
  video: [],
};

/**
 * Temporary migration scope: only these capabilities are checked.
 * Tasks 07–10 append their area; task 12 removes this list and passes every official capability.
 */
export const enabledAuthorValueCapabilities: readonly OfficialCapabilityName[] =
  [
    "chart",
    "footer-placeholder",
    "masters",
    "motion",
    "placeholder",
    "text",
    "transition",
  ];
