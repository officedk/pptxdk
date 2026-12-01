import assert from "node:assert/strict";
import { registerHooks } from "node:module";

const loaded = new Set<string>();
const hook = registerHooks({
  resolve(specifier, context, nextResolve) {
    const result = nextResolve(specifier, context);
    const match = /\/capabilities\/([^/]+)\//u.exec(result.url);
    if (match?.[1] !== undefined && match[1] !== "shared") loaded.add(match[1]);
    return result;
  },
});

try {
  const {
    officialCapabilityNames,
    officialCapabilityNameSchema,
    selectCapabilities,
  } = await import("@officedk/pptxdk/capabilities");
  const selection = officialCapabilityNameSchema.parse(process.argv[2]);
  assert(officialCapabilityNames.includes(selection));
  assert.deepEqual(
    [...loaded],
    [],
    "The extension entry loaded capability files before selection",
  );
  const modules = await selectCapabilities([selection]);
  assert.equal(modules.length, 1);
  assert.deepEqual(
    [...loaded],
    [selection],
    `Unexpected capability modules for ${selection}`,
  );
} finally {
  hook.deregister();
}
