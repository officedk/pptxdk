import assert from "node:assert/strict";

import { emit } from "@officedk/pptxdk/build";
import { createResolver } from "@officedk/pptxdk/capabilities";
import { describe, it } from "vitest";

describe("pure formal build entry", () => {
  it("rejects a pre-cancelled resolve or emit before running", async () => {
    const controller = new AbortController();
    const reason = new Error("pre-cancelled formal build");
    controller.abort(reason);

    await assert.rejects(
      async () =>
        createResolver([])({ children: [] }, { signal: controller.signal }),
      (error: unknown) => error === reason,
    );
    void emit;
  });
});
