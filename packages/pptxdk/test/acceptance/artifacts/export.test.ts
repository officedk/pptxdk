import assert from "node:assert/strict";
import { mkdir, readdir, writeFile } from "node:fs/promises";
import { join, resolve } from "node:path";

import { describe, it } from "vitest";

import { authorValueScenarios } from "../../schema-value-coverage/author-value-scenarios.ts";
import {
  runCapabilityScenario,
  runExternalFixtureScenarios,
} from "../acceptance-runner.ts";
import { externalFixtureScenarios } from "../external-fixtures.ts";

/**
 * On-demand export for desktop-engine audits. The schema coverage registry is the complete
 * per-capability scenario record, so reusing it keeps this export aligned with every acceptance
 * path without maintaining a second scenario list.
 */
describe("Acceptance artifact export", () => {
  it(
    "writes every capability and external fixture PPTX below the requested directory",
    async () => {
      const requested = process.env.PPTXDK_ACCEPTANCE_ARTIFACT_DIR;
      assert.ok(
        requested !== undefined && requested.trim() !== "",
        "Set PPTXDK_ACCEPTANCE_ARTIFACT_DIR to an empty export directory.",
      );
      const outputRoot = resolve(requested);
      const existing = await readdir(outputRoot).catch(() => []);
      assert.deepEqual(
        existing,
        [],
        "PPTXDK_ACCEPTANCE_ARTIFACT_DIR must name an empty or missing directory.",
      );

      const capabilityOutput = join(outputRoot, "capabilities");
      const scenarioIds = new Set<string>();
      let capabilityScenarioCount = 0;
      for (const scenarios of Object.values(authorValueScenarios)) {
        for (const scenario of scenarios) {
          assert.ok(
            !scenarioIds.has(scenario.id),
            `Duplicate capability scenario id: ${scenario.id}`,
          );
          scenarioIds.add(scenario.id);
          await runCapabilityScenario(scenario, {
            outputDir: capabilityOutput,
          });
          capabilityScenarioCount += 1;
        }
      }

      const fixtures = await runExternalFixtureScenarios(
        externalFixtureScenarios,
      );
      assert.equal(fixtures.results.length, 18);
      let externalFixtureCount = 0;
      for (const result of fixtures.results) {
        if (result.kind !== "importable" || result.rebuilt === undefined)
          continue;
        const directory = join(
          outputRoot,
          "external-fixtures",
          result.scenarioId,
        );
        await mkdir(directory, { recursive: true });
        await writeFile(join(directory, "rebuilt.pptx"), result.rebuilt.pptx);
        externalFixtureCount += 1;
      }
      assert.equal(externalFixtureCount, 17);

      await writeFile(
        join(outputRoot, "manifest.json"),
        `${JSON.stringify(
          {
            capabilityScenarioCount,
            capabilityDeckCount: capabilityScenarioCount * 2,
            externalFixtureCount,
          },
          null,
          2,
        )}\n`,
      );
    },
    15 * 60_000,
  );
});
