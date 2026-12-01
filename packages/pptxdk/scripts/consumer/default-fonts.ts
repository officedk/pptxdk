import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";

import {
  codegen,
  emit,
  importPptx,
  resolve,
  resolveOptionsSchema,
  buildOptionsSchema,
  build,
  BuildError,
  preview as rootPreview,
  type ResolveOptions,
} from "@officedk/pptxdk";
import {
  createResolver,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import {
  buildFromSource,
  previewFromSource,
  resolveFromSource,
} from "@officedk/pptxdk/node";
import { paint, preview, previewOptionsSchema } from "@officedk/pptxdk/preview";
import { deck, font, slide, text } from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";
import { PNG } from "pngjs";

const mixed = deck({ width: 480, height: 240 }).append(
  slide({ id: "offline" }).append(
    ...([400, 700] as const).map((fontWeight, index) =>
      text("季度报告 “Ready” 完成", {
        style: {
          position: "absolute",
          left: 12 + index * 220,
          top: 12,
          width: 110,
          fontSize: 24,
          fontWeight,
        },
      }),
    ),
  ),
);
for (const schema of [
  resolveOptionsSchema,
  buildOptionsSchema,
  previewOptionsSchema,
]) {
  assert(schema.safeParse({ useSystemFonts: true }).success);
  assert.equal(schema.safeParse({ useSystemFonts: "yes" }).success, false);
}
const resolution = await resolve(mixed);
assert.deepEqual(
  (await resolve(mixed, { useSystemFonts: true, capabilities: ["text"] }))
    .report.fonts,
  resolution.report.fonts,
);
assert.deepEqual(
  resolution.report.fonts.map(({ family, weight, hasResource }) => [
    family,
    weight,
    hasResource,
  ]),
  [
    ["Noto Sans SC", 400, true],
    ["Noto Sans SC", 700, true],
  ],
);
for (const object of resolution.report.slides[0]!.objects) {
  const metrics = object.textMetrics;
  assert(metrics?.status === "measured" && metrics.fits);
  assert(metrics.content.lineCount > 1);
}
const [page] = (await paint(resolution)).pages;
assert.deepEqual(page!.errors, []);
const image = PNG.sync.read(Buffer.from(page!.png!));
const ink = [0, 0];
for (let y = 0; y < image.height; y++) {
  for (let x = 0; x < image.width; x++) {
    const offset = 4 * (y * image.width + x);
    if (image.data[offset]! < 128 && image.data[offset + 3]! > 128) {
      ink[x < image.width / 2 ? 0 : 1]!++;
    }
  }
}
assert(ink.every((pixels) => pixels > 0));

for (const mode of [undefined, "subset", "full"] as const) {
  const { pptx } = await emit(resolution, { embedFonts: mode });
  const entries = unzipSync(pptx);
  const themeXml = strFromU8(entries["ppt/theme/theme1.xml"]!);
  for (const slot of ["majorFont", "minorFont"]) {
    assert(
      themeXml.includes(
        `<a:${slot}><a:latin typeface="Noto Sans SC"/><a:ea typeface="Noto Sans SC"/>`,
      ),
    );
  }
  const parts = Object.keys(entries).filter((path) =>
    path.endsWith(".fntdata"),
  );
  assert.equal(parts.length, mode === undefined ? 0 : 2);
  const presentation = strFromU8(entries["ppt/presentation.xml"]!);
  if (mode !== undefined) {
    assert.match(presentation, /<p:regular r:id=/);
    assert.match(presentation, /<p:bold r:id=/);
    assert.doesNotMatch(presentation, /<p:(?:italic|boldItalic) /);
    for (const part of parts) {
      const size = entries[part]!.byteLength;
      assert(mode === "subset" ? size < 100_000 : size > 10_000_000);
    }
  }
  const { document } = await importPptx(pptx);
  const { files } = codegen(document, { target: "vanilla" });
  const assets = Object.values(files).filter(
    (file) => file instanceof Uint8Array,
  );
  assert.equal(assets.length, parts.length);
  if (mode === "full") {
    // SHA-256 of the Google Fonts desktop package's unmodified static faces.
    assert.deepEqual(
      assets
        .map((bytes) => createHash("sha256").update(bytes).digest("hex"))
        .sort(),
      [
        "9a38ae0ab28cd5a256f9ea8e00dedc688aac17f7915fcb000572990afa956b96",
        "d45f67f0a7c0ca3f256950777ce6a61cc7ce5f9696d02900cbbaac25f8aa7d16",
      ],
    );
  }
  const rebuilt = await resolve(document);
  assert.deepEqual((await paint(rebuilt)).pages[0]!.errors, []);
  assert.equal(
    Object.keys(
      unzipSync((await emit(rebuilt, { embedFonts: mode })).pptx),
    ).filter((path) => path.endsWith(".fntdata")).length,
    parts.length,
  );
}

const body = font("ZCOOL XiaoWei", [{ data: readFileSync("XiaoWei.ttf") }]);
const themed = await resolve(
  deck({ theme: { fonts: { minor: body } } }).append(
    slide({ id: "themed" }).append(
      text("中文“字” and Latin", { style: { width: 160 } }),
    ),
  ),
);
assert.deepEqual(
  themed.report.fonts.map(({ family }) => family),
  ["ZCOOL XiaoWei"],
);
assert.deepEqual((await paint(themed)).pages[0]!.errors, []);

const overrides = await resolve(
  deck({
    theme: { fonts: { minor: body, minorEastAsian: "Noto Sans SC" } },
  }).append(
    slide({ id: "overrides" }).append(
      text("中文“字”", { id: "east-asian", style: { width: 160 } }),
      text("Local", {
        id: "local",
        style: { width: 160, fontFamily: "Noto Sans SC" },
      }),
    ),
  ),
);
assert.deepEqual(
  overrides.report.fonts.map(({ family }) => family),
  ["Noto Sans SC"],
);
const embedded = unzipSync(
  (await emit(overrides, { embedFonts: "subset" })).pptx,
);
assert.equal(
  Object.keys(embedded).filter((path) => path.endsWith(".fntdata")).length,
  1,
);
assert.doesNotMatch(strFromU8(embedded["ppt/presentation.xml"]!), /<p:bold /);

const heading = await resolve(
  deck({ theme: { fonts: { minorEastAsian: body } } }).append(
    slide({ id: "heading" }).append(
      text("标题“首”", { style: { width: 160, fontFamily: "major" } }),
    ),
  ),
);
assert.deepEqual(
  heading.report.fonts.map(({ family }) => family),
  ["Noto Sans SC"],
);

// This consumer runs without a discoverable Fontconfig service.
if (process.platform === "linux") {
  const { namedFace } = await import("./deck.ts");
  const extension = createResolver(await selectCapabilities(["text"]));
  for (const useSystemFonts of [false, true]) {
    const options: ResolveOptions = { useSystemFonts };
    const reason = options.useSystemFonts
      ? "system-query-failed"
      : "missing-resource";
    const source = { ...options, exportName: "namedFace" };
    for (const invoke of [
      () => resolve(namedFace, options),
      () => build(namedFace, options),
      () => rootPreview(namedFace, options),
      () => preview(namedFace, options),
      () => extension(namedFace, options),
      () => resolveFromSource("deck.ts", source),
      () => buildFromSource("deck.ts", source),
      () => previewFromSource("deck.ts", source),
    ]) {
      await assert.rejects(
        invoke(),
        (err: unknown) =>
          err instanceof BuildError &&
          err.diagnostics.some(
            (d) =>
              d.code === "font-unavailable" &&
              d.font.family === "Arial" &&
              d.reason === reason,
          ),
      );
    }
    for (const command of ["build", "preview"]) {
      const cli = spawnSync(
        process.execPath,
        [
          "node_modules/@officedk/pptxdk/dist/cli.js",
          command,
          "deck.ts",
          "--export",
          "namedFace",
          "--output",
          "structured",
          ...(useSystemFonts ? ["--use-system-fonts"] : []),
        ],
        { encoding: "utf8" },
      );
      assert.equal(cli.status, 1, cli.stderr);
      const failure = JSON.parse(cli.stderr);
      assert.equal(failure.variant, "buildFailed");
      assert.equal(failure.data.diagnostics[0].reason, reason);
    }
  }
}
