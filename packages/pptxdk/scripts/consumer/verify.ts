import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { registerHooks } from "node:module";

// Loading the vanilla path must not activate CLI process handling, React or rasterization.
const hook = registerHooks({
  resolve(specifier, context, nextResolve) {
    assert.doesNotMatch(
      specifier,
      /^(?:@boringparts\/cli-contract|@resvg\/resvg-js|react|react-reconciler)(?:\/|$)/,
    );
    return nextResolve(specifier, context);
  },
});
const { default: document } = await import("./deck.ts");
const { build, preview } = await import("@officedk/pptxdk");
const { bundledFonts } = await import("@officedk/pptxdk/node");
const built = await build(document, {
  embedFonts: "subset",
  fonts: [bundledFonts],
});
assert(built.pptx.byteLength > 0, "Expected non-empty installed-package PPTX");
await writeFile("sdk.pptx", built.pptx);
hook.deregister();

const {
  buildFromSource,
  importPptxFile,
  paintPng,
  previewFromSource,
  resolveFromSource,
} = await import("@officedk/pptxdk/node");

// The installed Node entry resolves source entries and imports a previously written package.
const resolved = await resolveFromSource("./deck.ts");
assert.equal(resolved.slides.length, 1);
const loaded = await importPptxFile("sdk.pptx");
assert(loaded.document);
const rootPreview = await preview(loaded.document, {
  fonts: [bundledFonts],
});
assert(rootPreview.pages.length > 0, "Expected preview pages");
for (const page of rootPreview.pages) {
  assert.deepEqual(page.errors, []);
  assert(page.svg?.trim().length, "Expected non-empty preview SVG");
}
const painted = await paintPng(resolved);
assert(painted.pages[0]?.png?.byteLength, "Expected non-empty paint PNG");

// The installed React entry builds and previews the TSX consumer through its Node source loader.
const reactBuilt = await buildFromSource("./react-components.tsx", {
  exportName: "ReactConsumerDeck",
  embedFonts: "subset",
});
assert(
  reactBuilt.pptx.byteLength > 0,
  "Expected non-empty installed-package React PPTX",
);
await writeFile("sdk-react.pptx", reactBuilt.pptx);
const reactPreview = await previewFromSource("./react-components.tsx", {
  exportName: "ReactConsumerDeck",
});
assert.equal(reactPreview.pages.length, 2);
for (const page of reactPreview.pages) {
  assert.deepEqual(page.errors, []);
  assert(page.svg?.trim().length, "Expected non-empty React preview SVG");
}
