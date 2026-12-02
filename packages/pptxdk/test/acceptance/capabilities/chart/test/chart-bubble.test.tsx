import assert from "node:assert/strict";

import { chart, deck, slide } from "@pptxdk/core/document";
import { BuildError } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { it } from "vitest";

it("rejects unequal X, Y and size vectors with an invalid-data diagnostic", async () => {
  const doc = deck({ width: 480, height: 320 }).append(slide({ id: "bubble" }).append(chart({
    groups: [{ kind: "bubble", data: { kind: "xy" }, series: [{ name: "Samples", x: [1], y: [2], size: [] }] }],
  })));
  await assert.rejects(createResolver([chartCapability])(doc), (error: unknown) => {
    assert.ok(error instanceof BuildError);
    assert.equal(error.diagnostics[0]?.code, "invalid-data", JSON.stringify(error.diagnostics));
    return true;
  });
});
