import assert from "node:assert/strict";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import {
  BuildError,
  build,
  font,
  resolve,
  type FontProvider,
} from "@officedk/pptxdk";
import {
  createResolver,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import {
  build as nodeBuild,
  buildFromSource,
  bundledFonts,
  previewFromSource,
  resolve as nodeResolve,
  resolveFromSource,
  systemFonts,
} from "@officedk/pptxdk/node";
import { preview } from "@officedk/pptxdk/preview";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

const jostBook = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url)),
);

const missingFontDoc = () =>
  deck().append(
    slide({ id: "s1" }).append(
      text("Default Noto Sans SC text", {
        id: "t1",
        style: { width: 200 },
      }),
    ),
  );

describe("root zero-font boundary and @officedk/pptxdk/node font conveniences", () => {
  it("keeps root entrypoints and createResolver free of default fonts and surfaces guidance in font-unavailable", async () => {
    const doc = missingFontDoc();
    const customResolve = createResolver(await selectCapabilities(["text"]));

    for (const run of [
      () => resolve(doc),
      () => build(doc),
      () => preview(doc),
      () => customResolve(doc),
    ]) {
      await assert.rejects(
        run,
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (diagnostic) =>
              diagnostic.code === "font-unavailable" &&
              diagnostic.reason === "missing-resource" &&
              diagnostic.message.includes("options.fonts") &&
              diagnostic.message.includes("@officedk/pptxdk/node"),
          ),
      );
    }

    const withExplicitFont = await resolve(doc, {
      fonts: [bundledFonts],
    });
    assert.equal(
      withExplicitFont.slide("s1").get("t1").textMetrics?.status,
      "measured",
    );
  });

  it("mounts bundledFonts offline by default in @officedk/pptxdk/node and respects options.fonts priority", async () => {
    const doc = deck().append(
      slide({ id: "s1" }).append(
        text("Regular", {
          id: "regular",
          style: { width: 200 },
        }),
        text("Bold", {
          id: "bold",
          style: { fontWeight: 700, width: 200 },
        }),
      ),
    );

    const resolved = await nodeResolve(doc);
    assert.equal(
      resolved.slide("s1").get("regular").textMetrics?.status,
      "measured",
    );
    assert.equal(
      resolved.slide("s1").get("bold").textMetrics?.status,
      "measured",
    );
    const built = await nodeBuild(doc, { embedFonts: "subset" });
    assert.ok(built.pptx.byteLength > 0);

    // bundledFonts serves weights 400/700 normal with canonical spacing and returns undefined otherwise.
    assert.ok(
      await bundledFonts({
        family: "  noto   sans  sc ",
        weight: 400,
        style: "normal",
      }),
    );
    assert.ok(
      await bundledFonts({
        family: "Noto Sans SC",
        weight: 700,
        style: "normal",
      }),
    );
    assert.equal(
      await bundledFonts({
        family: "Noto Sans SC",
        weight: 400,
        style: "italic",
      }),
      undefined,
    );
    assert.equal(
      await bundledFonts({
        family: "Other Font",
        weight: 400,
        style: "normal",
      }),
      undefined,
    );

    const controller = new AbortController();
    const cancelReason = new Error("caller aborted");
    controller.abort(cancelReason);
    await assert.rejects(
      async () =>
        bundledFonts(
          { family: "Noto Sans SC", weight: 400, style: "normal" },
          controller.signal,
        ),
      (error: unknown) => error === cancelReason,
    );

    // Caller options.fonts must precede bundledFonts and systemFonts.
    const calls: string[] = [];
    const overrideFont = font(
      "Noto Sans SC",
      [{ weight: 400, style: "normal", data: jostBook }],
      { substitute: true, embeddable: false },
    );
    const customDoc = deck().append(
      slide({ id: "s1" }).append(
        text("Custom First", {
          id: "t1",
          style: { fontFamily: "Noto Sans SC", fontWeight: 400, width: 200 },
        }),
        text("Jost Fallback", {
          id: "t2",
          style: { fontFamily: "Jost*", width: 200 },
        }),
      ),
    );
    const tailProvider: FontProvider = async (descriptor) => {
      calls.push(`tail:${descriptor.family}:${descriptor.weight}`);
      if (descriptor.family === "Jost*") {
        return jostBook;
      }
      return undefined;
    };
    const res = await nodeResolve(customDoc, {
      fonts: [overrideFont, tailProvider],
      useSystemFonts: false,
    });
    assert.equal(res.slide("s1").get("t1").textMetrics?.status, "measured");
    assert.equal(res.report.fonts[0]?.substitute, true);
    assert.equal(res.slide("s1").get("t2").textMetrics?.status, "measured");
    // Override took priority without querying bundledFonts or tail for Noto Sans SC 400.
    assert.deepEqual(calls, ["tail:Jost*:400"]);
  });

  it("shares Node font assembly across resolveFromSource, buildFromSource, and previewFromSource", async () => {
    const tempDir = mkdtempSync(join(tmpdir(), "pptxdk-rt03-node-src-"));
    try {
      const entry = join(tempDir, "deck.mjs");
      writeFileSync(
        entry,
        `import { deck, slide, text } from "@officedk/pptxdk/vanilla";
export default deck().append(
  slide({ id: "s1" }).append(
    text("Source Noto", { id: "t1", style: { width: 200 } }),
  ),
);
`,
        "utf8",
      );
      const r = await resolveFromSource(entry);
      assert.equal(r.slide("s1").get("t1").textMetrics?.status, "measured");
      const b = await buildFromSource(entry, { embedFonts: "subset" });
      assert.ok(b.pptx.byteLength > 0);
      const p = await previewFromSource(entry);
      assert.equal(p.pages.length, 1);

      // SystemFonts pre-aborted check ensures clean AbortSignal handling.
      const aborted = new AbortController();
      aborted.abort(new Error("aborted system query"));
      await assert.rejects(
        async () =>
          systemFonts(
            { family: "Arial", weight: 400, style: "normal" },
            aborted.signal,
          ),
        /aborted system query/,
      );
    } finally {
      rmSync(tempDir, { recursive: true, force: true });
    }
  });
});
