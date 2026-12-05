import assert from "node:assert/strict";
import { copyFile, readFile, writeFile } from "node:fs/promises";
import { registerHooks } from "node:module";

function patchTtfWeightClass(
  source: Uint8Array,
  weightClass: number,
): Uint8Array {
  const view = new DataView(
    source.buffer,
    source.byteOffset,
    source.byteLength,
  );
  const sfntVersion = view.getUint32(0);
  const numTables = view.getUint16(4);
  const tables = new Map<string, Uint8Array>();

  for (let index = 0; index < numTables; index += 1) {
    const recOffset = 12 + index * 16;
    const tag = String.fromCharCode(
      ...source.subarray(recOffset, recOffset + 4),
    );
    const offset = view.getUint32(recOffset + 8);
    const length = view.getUint32(recOffset + 12);
    const tableBytes = source.slice(offset, offset + length);
    if (tag === "OS/2") {
      new DataView(tableBytes.buffer).setUint16(4, weightClass);
    }
    tables.set(tag, tableBytes);
  }

  const sorted = [...tables.entries()].toSorted(([a], [b]) =>
    a < b ? -1 : a > b ? 1 : 0,
  );
  const count = sorted.length;
  const headerSize = 12 + count * 16;
  let totalSize = headerSize;
  for (const [, data] of sorted) {
    totalSize += Math.ceil(data.byteLength / 4) * 4;
  }

  const checksum = (bytes: Uint8Array): number => {
    const padded = Math.ceil(bytes.byteLength / 4) * 4;
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let sum = 0;
    for (let o = 0; o < padded; o += 4) {
      if (o + 4 <= bytes.byteLength) {
        sum = (sum + dv.getUint32(o)) >>> 0;
      } else {
        let word = 0;
        for (let b = 0; b < 4; b += 1) {
          word =
            (word << 8) | (o + b < bytes.byteLength ? (bytes[o + b] ?? 0) : 0);
        }
        sum = (sum + (word >>> 0)) >>> 0;
      }
    }
    return sum >>> 0;
  };

  const out = new Uint8Array(totalSize);
  const ov = new DataView(out.buffer);
  ov.setUint32(0, sfntVersion >>> 0);
  ov.setUint16(4, count);
  const entrySelector = Math.floor(Math.log2(Math.max(1, count)));
  const searchRange = (1 << entrySelector) * 16;
  ov.setUint16(6, searchRange);
  ov.setUint16(8, entrySelector);
  ov.setUint16(10, count * 16 - searchRange);

  let dataOff = headerSize;
  let headOff: number | undefined;
  for (const [i, [tag, raw]] of sorted.entries()) {
    const bytes =
      tag === "head" && raw.byteLength >= 12 ? new Uint8Array(raw) : raw;
    if (tag === "head" && bytes.byteLength >= 12) {
      new DataView(bytes.buffer).setUint32(8, 0);
      headOff = dataOff;
    }
    out.set(bytes, dataOff);
    const recOff = 12 + i * 16;
    for (let c = 0; c < 4; c += 1) out[recOff + c] = tag.charCodeAt(c);
    ov.setUint32(recOff + 4, checksum(bytes));
    ov.setUint32(recOff + 8, dataOff);
    ov.setUint32(recOff + 12, bytes.byteLength);
    dataOff += Math.ceil(bytes.byteLength / 4) * 4;
  }
  if (headOff !== undefined) {
    ov.setUint32(headOff + 8, (0xb1b0afba - checksum(out)) >>> 0);
  }
  return out;
}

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
const {
  BuildError,
  CapabilityError,
  PreviewPageRangeError,
  build,
  buildDiagnosticSchema,
  codegen,
  importPptx,
  isTheme,
  preview,
  resolve,
} = await import("@officedk/pptxdk");
const { selectCapabilities } = await import("@officedk/pptxdk/capabilities");
const { bundledFonts } = await import("@officedk/pptxdk/node");
assert.equal(typeof selectCapabilities, "function");
assert.equal(typeof PreviewPageRangeError, "function");
const built = await build(document, {
  embedFonts: "subset",
  fonts: [bundledFonts],
});
await writeFile("sdk.pptx", built.pptx);
hook.deregister();

const {
  buildFromSource,
  importPptxFile,
  paintPng,
  previewFromSource,
  previewPng,
  resolveFromSource,
} = await import("@officedk/pptxdk/node");
const resolved = await resolveFromSource("./deck.ts");
assert.equal(resolved.slides.length, 1);
assert.deepEqual(
  resolved.report.fonts.map(({ family, weight, hasResource }) => [
    family,
    weight,
    hasResource,
  ]),
  [["Noto Sans SC", 400, true]],
);
const { document: loaded } = await importPptxFile("sdk.pptx");
assert(loaded);
const result = await preview(loaded, { fonts: [bundledFonts] });
assert.equal(result.pages.length, 1);
assert.deepEqual(result.pages[0]?.errors, []);
assert(result.pages[0]?.svg?.includes("<svg"));
assert.equal("png" in result.pages[0], false);
const pngResult = await previewPng(loaded);
assert.equal(pngResult.pages.length, 1);
assert.deepEqual(pngResult.pages[0]?.errors, []);
assert.equal(pngResult.pages[0]?.svg, result.pages[0]?.svg);
assert(pngResult.pages[0]?.png?.byteLength);
const paintedPng = await paintPng(resolved);
assert.deepEqual(paintedPng.pages[0]?.errors, []);
assert(paintedPng.pages[0]?.png?.byteLength);

// Verify React consumer deck with Mount, fromVanilla (closed + slotted), placeholders CommonNode,
// omitted-metadata FontFace, and non-hundred fontWeight through buildFromSource & previewFromSource.
const reactBuilt = await buildFromSource("./react-components.tsx", {
  exportName: "ReactConsumerDeck",
  embedFonts: "subset",
});
assert.equal(reactBuilt.report.slides.length, 2);
assert(
  reactBuilt.report.fonts.some(
    (entry) =>
      entry.family === "Jost*" && entry.weight === 400 && entry.hasResource,
  ),
);
const reactPreview = await previewFromSource("./react-components.tsx", {
  exportName: "ReactConsumerDeck",
});
assert.equal(reactPreview.pages.length, 2);
assert.deepEqual(reactPreview.pages[0]?.errors, []);
assert.deepEqual(reactPreview.pages[1]?.errors, []);
assert(reactPreview.pages[0]?.svg?.includes("<svg"));
assert(reactPreview.pages[1]?.svg?.includes("<svg"));
assert(reactPreview.pages[0]?.png?.byteLength);
assert(reactPreview.pages[1]?.png?.byteLength);

function collectNodeText(node: unknown, out: string[] = []): string[] {
  if (typeof node === "string") {
    out.push(node);
    return out;
  }
  if (typeof node === "object" && node !== null) {
    if ("text" in node && typeof node.text === "string") {
      out.push(node.text);
    }
    if ("children" in node && Array.isArray(node.children)) {
      for (const child of node.children) {
        collectNodeText(child, out);
      }
    }
  }
  return out;
}

const importBytes = new Uint8Array(reactBuilt.pptx);
const pendingImport = importPptx(importBytes);
assert(pendingImport instanceof Promise);
importBytes.fill(0);
const { document: importedReact } = await pendingImport;
const importedSlides = importedReact.children.filter(
  (child) => child.type === "slide",
);
assert.equal(importedSlides.length, 2);
const reactText = importedSlides
  .flatMap((slideNode) => collectNodeText(slideNode))
  .join("\n");
for (const expectedText of [
  "Bridged closed badge",
  "Bridged slotted shell",
  "Adopted closed node",
  "Mounted slot child",
  "Imperative placeholder body",
]) {
  assert(
    reactText.includes(expectedText),
    `Expected imported React deck to preserve ${expectedText}`,
  );
}

// Verify expandFragment returns frozen ownerless CommonNode[] from the packed tarball.
const { Fragment, createElement } = await import("react");
const {
  Box,
  Comment,
  Deck,
  Row,
  Slide: ReactSlide,
  Text,
  expandFragment,
} = await import("@officedk/pptxdk/react");
const misplacedRow = () =>
  createElement(Fragment, null, createElement(Row, { id: "totals" }));
const composedDeck = createElement(
  Deck,
  null,
  createElement(ReactSlide, { id: "sales" }, createElement(misplacedRow)),
);
for (const invoke of [
  () => build(composedDeck, { capabilities: [] }),
  () =>
    resolveFromSource("./react-components.tsx", {
      exportName: "MisplacedTableRow",
      capabilities: [],
    }),
]) {
  await assert.rejects(invoke, (error: unknown) => {
    assert(error instanceof BuildError);
    assert.deepEqual(error.diagnostics, [
      {
        code: "invalid-structure",
        path: "deck/slide[sales]/row[totals]",
        message: "Row must be a direct child of Table.",
      },
    ]);
    return true;
  });
}
const composed = await resolveFromSource("./react-components.tsx", {
  exportName: "ComposedTable",
  capabilities: ["table"],
});
assert.equal(composed.slide("sales").get("summary-table").kind, "table");

const fragmentNodes = await expandFragment(
  createElement(
    Fragment,
    null,
    createElement(Text, { id: "frag-1" }, "Fragment A"),
    createElement(Text, { id: "frag-2" }, "Fragment B"),
  ),
  { signal: new AbortController().signal },
);
assert.equal(fragmentNodes.length, 2);
assert.equal(Object.isFrozen(fragmentNodes), true);
assert.equal(
  fragmentNodes.every((node) => node.parent === undefined),
  true,
);

const { box, comment, darker, deck, defineTheme, font, lighter, shape, slide } =
  await import("@officedk/pptxdk/vanilla");
const strip = box({ id: "strip", style: { display: "flex", gap: 2 } }).append(
  box({ style: { width: 30, height: 20 } }),
  box({ id: "second", style: { width: 30, height: 20 } }),
);
const layoutDeck = deck().append(slide({ id: "gaps" }).append(strip));
strip.style({ gap: 8 });
const solved = await resolve(layoutDeck);
assert.equal(solved.slide("gaps").get("strip").get("second").box?.x, 38);
strip.style({ display: "block" });
await assert.rejects(
  resolve(layoutDeck),
  (error: unknown) =>
    error instanceof BuildError &&
    error.diagnostics.some(
      ({ code, path, message, field }) =>
        code === "invalid-style" &&
        path.endsWith("/box[strip]") &&
        field === "style.gap" &&
        message.includes("gap"),
    ),
);
strip.style({ gap: undefined });
const blockLayout = await resolve(layoutDeck);
assert.equal(blockLayout.slide("gaps").get("strip").get("second").box?.y, 20);

const commentProps = { id: "review", author: "Ada Lovelace" };
const commentText = "Packed review";
const authoredReview = createElement(
  Deck,
  null,
  createElement(
    ReactSlide,
    { id: "review-page" },
    createElement(Comment, { ...commentProps, children: commentText }),
  ),
);
const commandReview = deck().append(
  slide({ id: "review-page" }).append(comment(commentProps, commentText)),
);
await assert.rejects(
  build(authoredReview, { capabilities: [] }),
  (error: unknown) =>
    error instanceof BuildError &&
    error.diagnostics[0]?.code === "missing-capability",
);
const packedReview = await build(authoredReview, {
  capabilities: ["comment"],
});
assert.equal(packedReview.slide("review-page").get("review").kind, "comment");
assert.equal(packedReview.report.slides[0]?.comments?.[0]?.initials, "AL");
assert.deepEqual(
  packedReview.report,
  (await build(commandReview, { capabilities: ["comment"] })).report,
);

// Verify omitted-metadata FontFace infers a non-hundred usWeightClass (350) and roundtrips through importPptx.
const jost350Bytes = patchTtfWeightClass(
  new Uint8Array(await readFile(new URL("./Jost.ttf", import.meta.url))),
  350,
);
const jost350Family = font("Jost*", [{ data: jost350Bytes }]);
const customWeightDeck = deck({
  width: 640,
  height: 360,
  theme: defineTheme({
    name: "Weight350",
    fonts: { major: jost350Family, minor: jost350Family },
  }),
}).append(
  slide({ id: "w350" }).append(
    shape("DemiLight 350", {
      id: "w350-shape",
      style: {
        position: "absolute",
        left: 24,
        top: 24,
        width: 300,
        height: 48,
        fontFamily: jost350Family,
        fontWeight: 350,
      },
    }),
  ),
);
const built350 = await build(customWeightDeck, { embedFonts: "subset" });
assert(
  built350.report.fonts.some(
    (entry) =>
      entry.family === "Jost*" && entry.weight === 350 && entry.hasResource,
  ),
);
const { document: imported350 } = await importPptx(built350.pptx);
const importedTheme = imported350.props["theme"];
assert(isTheme(importedTheme));
const majorFont = importedTheme.fonts?.major;
assert(typeof majorFont === "object" && majorFont !== null);
assert.equal(majorFont.faces?.[0]?.weight, 350);
// The full font and its valid subset have identical face metadata and distinct bytes.
const subsetFace = majorFont.faces?.[0];
assert(subsetFace);
const conflictingFamily = font("Jost*", [{ data: jost350Bytes }, subsetFace]);
await assert.rejects(
  build(
    deck().append(
      slide({ id: "conflict" }).append(
        shape("350", {
          id: "label",
          style: {
            width: 90,
            height: "auto",
            fontWeight: 350,
            fontFamily: conflictingFamily,
          },
        }),
      ),
    ),
  ),
  (error: unknown) => {
    assert(error instanceof BuildError);
    const diag = buildDiagnosticSchema.parse(error.diagnostics[0]);
    assert.equal(diag.code, "font-resource-conflict");
    assert.deepEqual(diag.font, {
      family: "Jost*",
      weight: 350,
      style: "normal",
    });
    assert.equal(diag.path, "deck/slide[conflict]/shape[label]");
    return true;
  },
);
const generated350 = codegen(imported350, { target: "vanilla" });
const generatedSource350 = generated350.files[generated350.entry];
assert.equal(typeof generatedSource350, "string");
assert.match(generatedSource350 as string, /weight:\s*350\b/u);
assert.match(generatedSource350 as string, /fontWeight:\s*350\b/u);

// Verify closed OOXML theme normalization, Slide themeOverride + lighter/darker roundtrip,
// and runtime rejection of invalid theme definitions, removed container theme props, and invalid style colors.
await copyFile("Jost.ttf", "Jost-copy.ttf");
const jost400Family = font("Jost*", [
  { data: await readFile("Jost.ttf") },
  { data: await readFile("Jost-copy.ttf") },
]);
const normalizedTheme = defineTheme({
  name: "Normalized Consumer",
  colors: { accent1: "#abc", accent2: " #1a2b3c " as never },
  fonts: { major: jost400Family, minor: jost400Family },
});
assert.equal(normalizedTheme.colors.accent1, "#AABBCC");
assert.equal(normalizedTheme.colors.accent2, "#1A2B3C");

const overrideRoundtripDeck = deck({
  width: 640,
  height: 360,
  theme: normalizedTheme,
}).append(
  slide({
    id: "override-slide",
    themeOverride: {
      colors: { accent1: "#c00" },
      fonts: { major: jost400Family, minor: jost400Family },
    },
  }).append(
    shape("Theme override roundtrip", {
      id: "override-shape",
      style: {
        position: "absolute",
        left: 24,
        top: 24,
        width: 240,
        height: 48,
        background: lighter("accent2", 0.85),
        color: darker("accent1", 0.25),
        fontFamily: "major",
      },
    }),
  ),
);
const overrideBuilt = await build(overrideRoundtripDeck, {
  embedFonts: "subset",
});
assert.equal(
  overrideBuilt.slide("override-slide").get("override-shape").textMetrics
    ?.status,
  "measured",
);
const { document: importedOverride, report: overrideImportReport } =
  await importPptx(overrideBuilt.pptx);
assert.deepEqual(overrideImportReport.diagnostics, []);
const importedOverrideSlide = importedOverride.children.find(
  (child) =>
    typeof child === "object" && child !== null && child.type === "slide",
);
assert(
  typeof importedOverrideSlide === "object" &&
    importedOverrideSlide !== null &&
    "props" in importedOverrideSlide,
);
const importedSlideOverride = importedOverrideSlide.props["themeOverride"] as
  | { readonly colors?: { readonly accent1?: string } }
  | undefined;
assert.equal(importedSlideOverride?.colors?.accent1, "#CC0000");
const overrideVanilla = codegen(importedOverride, { target: "vanilla" });
const overrideVanillaSource = overrideVanilla.files[overrideVanilla.entry];
assert.equal(typeof overrideVanillaSource, "string");
assert.match(overrideVanillaSource as string, /#AABBCC/u);
assert.match(overrideVanillaSource as string, /#1A2B3C/u);
assert.match(overrideVanillaSource as string, /#CC0000/u);
assert.match(overrideVanillaSource as string, /lighter\(/u);
assert.match(overrideVanillaSource as string, /darker\(/u);

for (const invalidTheme of [
  { colors: { accent1: "#11223380" } },
  { fonts: { major: "major" } },
  { fonts: { minor: "minor" } },
  { fonts: { major: "+mj-lt" } },
  { colors: { followHlink: "#112233" } },
]) {
  assert.throws(
    () => defineTheme(invalidTheme as never),
    (error: unknown) =>
      error instanceof CapabilityError && error.code === "invalid-theme",
  );
}

await assert.rejects(
  build(
    createElement(
      Deck,
      null,
      createElement(
        ReactSlide,
        { id: "bad-react-box" },
        createElement(Box, { theme: {} } as never),
      ),
    ),
  ),
  (error: unknown) =>
    error instanceof BuildError &&
    error.diagnostics[0]?.code === "unknown-prop",
);

await assert.rejects(
  build(
    deck().append(
      slide({ id: "bad-vanilla-box" }).append(box({ theme: {} } as never)),
    ),
  ),
  (error: unknown) =>
    error instanceof BuildError &&
    error.diagnostics[0]?.code === "unknown-prop",
);

await assert.rejects(
  build(
    deck().append(
      slide({ id: "bad-style-color" }).append(
        shape("Bad color", { style: { color: "tileAccent" as never } }),
      ),
    ),
  ),
  (error: unknown) =>
    error instanceof BuildError &&
    error.diagnostics[0]?.code === "invalid-style",
);
