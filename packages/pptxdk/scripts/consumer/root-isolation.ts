import assert from "node:assert/strict";
import fs from "node:fs";
import fsPromises from "node:fs/promises";
import { registerHooks, syncBuiltinESMExports } from "node:module";
import { mock } from "node:test";

const syncRead = mock.method(fs, "readFileSync");
const asyncRead = mock.method(fsPromises, "readFile");
syncBuiltinESMExports();
function fontReads(
  calls: readonly { readonly arguments: readonly unknown[] }[],
) {
  return calls.flatMap(
    (call) =>
      /NotoSansSC-(Regular|Bold)\.ttf$/u.exec(String(call.arguments[0]))?.[1] ??
      [],
  );
}

// Authoring factories, schemas, read-only queries, and lightweight codegen contributions
// can be loaded from the root barrel before selecting a capability runtime.
const lightweightSharedFile =
  /^(?:[^/]+-(?:codegen|declaration|schemas|slots)|(?:audio|video)-source|print-header-footer-schema|motion-query|transition-api)\.[jt]s$/u;
const lightweightChartFile =
  /^(?:analysis-lines|blank-values|chart-axes|chart-fill|chart-labels|chart-model|chart-schema-fields|chart-topology|circular-kind|circular-series|date-axis)\.[jt]s$|^groups\/(?:families|resolve-context|[^/]+\/(?:prices|resolve|schema|types))\.[jt]s$/u;

function isLightweightCapabilityFile(
  capability: string,
  file: string,
): boolean {
  if (lightweightSharedFile.test(file)) return true;
  return capability === "chart" && lightweightChartFile.test(file);
}

const loaded = new Set<string>();
const hook = registerHooks({
  load(url, context, nextLoad) {
    const path = /\/capabilities\/([^/]+)\/(.+)$/u.exec(url);
    if (
      path?.[1] &&
      path[2] &&
      path[1] !== "shared" &&
      !isLightweightCapabilityFile(path[1], path[2])
    ) {
      loaded.add(path[1]);
    }
    return nextLoad(url, context);
  },
});
try {
  const root = await import("@officedk/pptxdk");
  const scenario = process.argv[2];
  assert.deepEqual([...loaded], []);
  assert(root.buildOptionsSchema.safeParse({ capabilities: [] }).success);
  assert.deepEqual(fontReads(asyncRead.mock.calls), []);
  if (scenario !== "import") {
    const { deck, slide, text } = await import("@officedk/pptxdk/vanilla");
    const page = slide({ id: "page" });
    const doc = deck({ width: 320, height: 180 }).append(page);
    if (scenario === "empty") {
      assert((await root.build(doc, { capabilities: [] })).pptx.length > 0);
      assert.deepEqual([...loaded], []);
      assert.deepEqual(fontReads(asyncRead.mock.calls), []);
    } else {
      assert.equal(scenario, "text");
      page.append(
        text("Selected", { id: "title", style: { width: 200, height: 50 } }),
      );
      const options = { capabilities: ["text", "text"] } as const;
      assert((await root.build(doc, options)).pptx.length > 0);
      const resolution = await root.resolve(doc, options);
      await root.emit(resolution);
      await (await import("@officedk/pptxdk/preview")).paint(resolution);
      assert.deepEqual([...loaded], ["text"]);
      assert.deepEqual(fontReads(asyncRead.mock.calls), ["Regular"]);
      const { officialCapabilityNames } =
        await import("@officedk/pptxdk/capabilities");
      await root.build(doc);
      assert.deepEqual([...loaded].sort(), [...officialCapabilityNames].sort());
    }
  }
  assert.deepEqual(fontReads(syncRead.mock.calls), []);
} finally {
  mock.restoreAll();
  syncBuiltinESMExports();
  hook.deregister();
}
