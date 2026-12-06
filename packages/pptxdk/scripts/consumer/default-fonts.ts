import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";

import {
  resolve as rootResolve,
  resolveOptionsSchema,
  buildOptionsSchema,
  build as rootBuild,
  BuildError,
  preview as rootPreview,
  type ResolveOptions,
} from "@officedk/pptxdk";
import {
  createResolver,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import {
  build as nodeBuild,
  buildFromSource,
  buildFromSourceOptionsSchema,
  bundledFonts,
  nodeBuildOptionsSchema,
  nodePreviewOptionsSchema,
  nodeResolveOptionsSchema,
  paintPng,
  previewFromSource,
  previewFromSourceOptionsSchema,
  previewPng,
  resolve as nodeResolve,
  resolveFromSource,
  resolveFromSourceOptionsSchema,
  systemFonts,
  type NodeResolveOptions,
} from "@officedk/pptxdk/node";
import { paint, preview, previewOptionsSchema } from "@officedk/pptxdk/preview";
import { deck, font, slide, text } from "@officedk/pptxdk/vanilla";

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
  assert(schema.safeParse({ fonts: [bundledFonts] }).success);
  assert.equal(schema.safeParse({ useSystemFonts: true }).success, false);
  assert.equal(schema.safeParse({ fonts: "bad" }).success, false);
}
for (const schema of [
  nodeResolveOptionsSchema,
  nodeBuildOptionsSchema,
  nodePreviewOptionsSchema,
  resolveFromSourceOptionsSchema,
  buildFromSourceOptionsSchema,
  previewFromSourceOptionsSchema,
]) {
  assert(schema.safeParse({ useSystemFonts: true }).success);
  assert(schema.safeParse({ fonts: [bundledFonts, systemFonts] }).success);
  assert.equal(schema.safeParse({ useSystemFonts: "yes" }).success, false);
  assert.equal(schema.safeParse({ fonts: "bad" }).success, false);
}
await assert.rejects(
  rootResolve(mixed),
  (err: unknown) =>
    err instanceof BuildError &&
    err.diagnostics.some(
      (d) =>
        d.code === "font-unavailable" &&
        d.reason === "missing-resource" &&
        d.message.includes("options.fonts") &&
        d.message.includes("@officedk/pptxdk/node"),
    ),
);
const rootExplicitOptions: ResolveOptions = { fonts: [bundledFonts] };
const resolution = await nodeResolve(mixed);
assert.deepEqual(
  (await rootResolve(mixed, rootExplicitOptions)).report.fonts,
  resolution.report.fonts,
);
assert.deepEqual(
  (await nodeResolve(mixed, { useSystemFonts: true, capabilities: ["text"] }))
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
const [svgPage] = (await paint(resolution)).pages;
assert.deepEqual(svgPage!.errors, []);
assert(svgPage!.svg?.includes("<svg"));
assert.equal("png" in svgPage!, false);
const [page] = (await paintPng(resolution)).pages;
assert.deepEqual(page!.errors, []);
assert.equal(page!.svg, svgPage!.svg);
assert(page!.png?.byteLength, "Expected non-empty PNG preview");

const body = font("ZCOOL XiaoWei", [{ data: readFileSync("XiaoWei.ttf") }]);
const themed = await rootResolve(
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

const overrides = await nodeResolve(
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

const heading = await nodeResolve(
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
  for (const useSystem of [false, true]) {
    const crossOptions: ResolveOptions = useSystem
      ? { fonts: [systemFonts] }
      : {};
    const expectedReason = useSystem
      ? "system-query-failed"
      : "missing-resource";
    for (const invoke of [
      () => rootResolve(namedFace, crossOptions),
      () => rootBuild(namedFace, crossOptions),
      () => rootPreview(namedFace, crossOptions),
      () => preview(namedFace, crossOptions),
      () => extension(namedFace, crossOptions),
    ]) {
      await assert.rejects(
        invoke(),
        (err: unknown) =>
          err instanceof BuildError &&
          err.diagnostics.some(
            (d) =>
              d.code === "font-unavailable" &&
              d.font.family === "Arial" &&
              d.reason === expectedReason &&
              (expectedReason !== "missing-resource" ||
                (d.message.includes("options.fonts") &&
                  d.message.includes("@officedk/pptxdk/node"))),
          ),
      );
    }
  }
  for (const useSystemFonts of [false, true]) {
    const options: NodeResolveOptions = { useSystemFonts };
    const reason = options.useSystemFonts
      ? "system-query-failed"
      : "missing-resource";
    const source = { ...options, exportName: "namedFace" };
    for (const invoke of [
      () => nodeResolve(namedFace, options),
      () => nodeBuild(namedFace, options),
      () => previewPng(namedFace, options),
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
