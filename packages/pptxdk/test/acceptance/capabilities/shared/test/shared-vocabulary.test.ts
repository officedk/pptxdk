import assert from "node:assert/strict";

import { describe, it } from "vitest";

import {
  runCapabilityScenario,
  type CapabilityScenario,
} from "../../../acceptance-runner.ts";
import { chartNestedVocabularyScenario } from "../chart-nested-vocabulary-scenario.ts";
import { buildMediaGeometryScenario } from "../media-geometry-scenario.ts";
import { motionVocabularyScenario } from "../motion-vocabulary-scenario.ts";
import { buildStyleVocabularyScenario } from "../style-vocabulary-scenario.ts";
import {
  deckDefaultStyleScenarios,
  textStylesVocabularyScenario,
} from "../text-styles-vocabulary-scenario.ts";
import { themeVocabularyScenario } from "../theme-vocabulary-scenario.ts";

const styleVocabularyCapabilities = [
  "audio",
  "box",
  "chart",
  "group",
  "image",
  "line",
  "masters",
  "notes",
  "placeholder",
  "shape",
  "slide-background",
  "table",
  "text",
  "transition",
  "video",
] as const;

const sharedVocabularyScenarios: readonly CapabilityScenario[] = [
  ...styleVocabularyCapabilities.map((capability) =>
    buildStyleVocabularyScenario(capability),
  ),
  buildMediaGeometryScenario("image"),
  buildMediaGeometryScenario("video"),
  chartNestedVocabularyScenario,
  motionVocabularyScenario,
  textStylesVocabularyScenario,
  ...deckDefaultStyleScenarios,
  themeVocabularyScenario,
];

describe("Shared vocabulary capability scenarios", () => {
  for (const scenario of sharedVocabularyScenarios) {
    it(`verifies dual-author parity, zero preview errors, and native roundtrip for ${scenario.id}`, async () => {
      const execution = await runCapabilityScenario(scenario);
      assert.equal(execution.runs.length, 2);
      assert.deepEqual(
        execution.runs.map((run) => run.author),
        ["jsx", "document"],
      );
      assert.deepEqual(execution.roundtrip.importReport.diagnostics, []);
    }, 60_000);
  }
});
