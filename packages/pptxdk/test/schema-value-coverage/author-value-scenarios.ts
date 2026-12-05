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
  "footer-placeholder": [],
  group: [],
  image: [],
  line: [],
  masters: [],
  motion: [],
  notes: [],
  placeholder: [],
  shape: [],
  "slide-background": [],
  table: [],
  text: [],
  transition: [],
  video: [],
};

/**
 * Temporary migration scope: only these capabilities are checked.
 * Tasks 07–10 append their area; task 12 removes this list and passes every official capability.
 */
export const enabledAuthorValueCapabilities: readonly OfficialCapabilityName[] =
  ["chart"];
