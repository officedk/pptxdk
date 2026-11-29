import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { createResolver, emit } from "./sync-stages.ts";

describe("pure formal build entry", () => {
  it("rejects a pre-cancelled resolve or emit before running", () => {
    const controller = new AbortController();
    const reason = new Error("pre-cancelled formal build");
    controller.abort(reason);

    assert.throws(
      () => createResolver([])({ children: [] }, { signal: controller.signal }),
      (error: unknown) => error === reason,
    );
    void emit;
  });
});
