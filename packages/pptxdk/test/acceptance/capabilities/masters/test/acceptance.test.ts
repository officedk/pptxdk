import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import { mastersAuthorValueScenario } from "./author-value-mechanisms.ts";
import { footerAuthorValueScenarios } from "./footer-author-value-scenarios.ts";
import {
  footerBodyInheritanceScenario,
  footerCapabilityOwnershipScenario,
  footerPlaceholderScenario,
} from "./footer-mechanisms.ts";
import {
  layoutInheritanceOverrideScenario,
  masterLayoutOwnershipScenario,
} from "./master-layout-mechanisms.ts";
import { masterSharedCanvasScenario } from "./shared-canvas-mechanisms.ts";
import { themeGradientScenario } from "./theme-gradient-mechanisms.ts";
import { nativeThemesRoundtripScenario } from "./theme-mechanisms.ts";

describe("Masters capability acceptance", () => {
  it("runs masters, layout, theme, and footer dual-author scenarios through the shared runner", async () => {
    for (const scenario of [
      mastersAuthorValueScenario,
      masterLayoutOwnershipScenario,
      layoutInheritanceOverrideScenario,
      masterSharedCanvasScenario,
      footerPlaceholderScenario,
      footerBodyInheritanceScenario,
      footerCapabilityOwnershipScenario,
      nativeThemesRoundtripScenario,
      themeGradientScenario,
      ...footerAuthorValueScenarios,
    ]) {
      const execution = await runCapabilityScenario(scenario);
      assert.equal(execution.runs.length, 2);
      assert.deepEqual(
        execution.runs.map((run) => run.author),
        ["jsx", "document"],
      );
      assert.deepEqual(execution.roundtrip.importReport.diagnostics, []);
    }
  }, 120_000);
});
