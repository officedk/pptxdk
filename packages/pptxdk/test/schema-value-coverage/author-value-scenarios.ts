import type { OfficialCapabilityName } from "@officedk/pptxdk/capabilities";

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
  chart: [],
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
  motion: [],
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
  transition: [],
  video: [],
};

/**
 * Temporary migration scope: only these capabilities are checked.
 * Tasks 07–10 append their area; task 12 removes this list and passes every official capability.
 */
export const enabledAuthorValueCapabilities: readonly OfficialCapabilityName[] =
  ["footer-placeholder", "masters", "placeholder", "text"];
