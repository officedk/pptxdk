import type { OfficialCapabilityName } from "@officedk/pptxdk/capabilities";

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
  [];
