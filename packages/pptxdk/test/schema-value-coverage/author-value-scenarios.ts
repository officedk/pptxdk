import type { OfficialCapabilityName } from "@officedk/pptxdk/capabilities";

import { motionRoundtripScenario } from "../acceptance/capabilities/motion/test/mechanisms.ts";
import {
  motionPositiveScenario,
  motionVariantsScenario,
} from "../acceptance/capabilities/motion/test/scenarios.ts";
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
  chart: [],
  comment: [],
  "footer-placeholder": [],
  group: [],
  image: [],
  line: [],
  masters: [],
  motion: [
    motionPositiveScenario,
    motionVariantsScenario,
    motionRoundtripScenario,
  ],
  notes: [],
  placeholder: [],
  shape: [],
  "slide-background": [],
  table: [],
  text: [],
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
  ["motion", "transition"];
