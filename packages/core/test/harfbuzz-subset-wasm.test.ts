import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";

import { inflateSync } from "fflate";
import { describe, it } from "vitest";

import {
  instantiateFont,
  prewarmHarfBuzzSubset,
} from "#/capabilities/shared/font/font-subset.ts";
import { harfbuzzSubsetWasmBase64 } from "#/capabilities/shared/font/harfbuzz-subset-wasm.ts";
import { base64ToBytes } from "#/kernel/base64.ts";

const hebrewVariableBytes = new Uint8Array(
  readFileSync(new URL("./assets/fonts/NotoSansHebrew.ttf", import.meta.url)),
);

describe("HarfBuzz subset WASM compressed lazy module and async prewarm", () => {
  it("decompresses harfbuzz-subset-wasm.ts identically byte-for-byte to harfbuzzjs/dist/harfbuzz-subset.wasm", () => {
    const require = createRequire(import.meta.url);
    const expected = new Uint8Array(
      readFileSync(require.resolve("harfbuzzjs/dist/harfbuzz-subset.wasm")),
    );
    const actual = inflateSync(base64ToBytes(harfbuzzSubsetWasmBase64));
    assert.equal(actual.byteLength, expected.byteLength);
    assert.deepEqual(actual, expected);
  });

  it("rejects synchronous instantiateFont before async prewarm without falling back to synchronous WebAssembly.Module", () => {
    const originalModule = WebAssembly.Module;
    WebAssembly.Module = function ForbiddenSyncWasmCompile() {
      throw new RangeError(
        "WebAssembly.Module() synchronous compilation is forbidden",
      );
    } as unknown as typeof WebAssembly.Module;
    try {
      assert.throws(
        () => instantiateFont(hebrewVariableBytes, new Map([["wght", 500]])),
        /prewarm/iu,
      );
    } finally {
      WebAssembly.Module = originalModule;
    }
  });

  it("shares one async WebAssembly.instantiate prewarm across concurrent requests and cancels only the aborted caller", async () => {
    const started = Promise.withResolvers<void>();
    const release = Promise.withResolvers<void>();
    const originalInstantiate = WebAssembly.instantiate;
    let calls = 0;
    WebAssembly.instantiate = (async (
      ...args: Parameters<typeof WebAssembly.instantiate>
    ) => {
      calls += 1;
      started.resolve();
      await release.promise;
      return originalInstantiate(...args);
    }) as typeof WebAssembly.instantiate;

    try {
      const controller = new AbortController();
      const reason = new Error("aborted prewarm waiter");
      const cancelled = prewarmHarfBuzzSubset(controller.signal);
      const continuing = prewarmHarfBuzzSubset();
      const rejected = assert.rejects(
        cancelled,
        (err: unknown) => err === reason,
      );

      await Promise.race([
        started.promise,
        continuing.then(() =>
          assert.fail("Expected async WebAssembly.instantiate call"),
        ),
      ]);
      controller.abort(reason);
      await rejected;
      release.resolve();
      await continuing;
      assert.equal(calls, 1);

      const pinned = instantiateFont(
        hebrewVariableBytes,
        new Map([["wght", 500]]),
      );
      assert.ok(pinned.byteLength > 0);
    } finally {
      WebAssembly.instantiate = originalInstantiate;
    }
  });
});
