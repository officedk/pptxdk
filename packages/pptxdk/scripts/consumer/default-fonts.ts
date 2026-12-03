import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";

import {
  codegen,
  emit,
  importPptx,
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
import { strFromU8, unzipSync, unzlibSync } from "fflate";

function paethPredictor(a: number, b: number, c: number): number {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
}

function decodeRgbaPng(bytes: Uint8Array): {
  readonly width: number;
  readonly height: number;
  readonly data: Uint8Array;
} {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let width = 0;
  let height = 0;
  let colorType = 0;
  const idat: Uint8Array[] = [];
  for (let offset = 8; offset + 12 <= bytes.length;) {
    const length = view.getUint32(offset);
    const type = String.fromCharCode(
      bytes[offset + 4]!,
      bytes[offset + 5]!,
      bytes[offset + 6]!,
      bytes[offset + 7]!,
    );
    const payload = bytes.subarray(offset + 8, offset + 8 + length);
    if (type === "IHDR") {
      const pView = new DataView(
        payload.buffer,
        payload.byteOffset,
        payload.byteLength,
      );
      width = pView.getUint32(0);
      height = pView.getUint32(4);
      colorType = payload[9]!;
      assert.equal(payload[8], 8);
      assert(colorType === 2 || colorType === 6);
      assert.equal(payload[12], 0);
    } else if (type === "IDAT") {
      idat.push(payload);
    } else if (type === "IEND") {
      break;
    }
    offset += 12 + length;
  }
  const merged = new Uint8Array(idat.reduce((n, c) => n + c.length, 0));
  let cursor = 0;
  for (const chunk of idat) {
    merged.set(chunk, cursor);
    cursor += chunk.length;
  }
  const raw = unzlibSync(merged);
  const channels = colorType === 6 ? 4 : 3;
  const stride = width * channels;
  const rgba = new Uint8Array(width * height * 4);
  let prev = new Uint8Array(stride);
  let curr = new Uint8Array(stride);
  for (let y = 0; y < height; y += 1) {
    const rowStart = y * (1 + stride);
    const filter = raw[rowStart]!;
    for (let i = 0; i < stride; i += 1) {
      const x = raw[rowStart + 1 + i]!;
      const a = i >= channels ? curr[i - channels]! : 0;
      const b = prev[i]!;
      const c = i >= channels ? prev[i - channels]! : 0;
      let pred = 0;
      if (filter === 1) pred = a;
      else if (filter === 2) pred = b;
      else if (filter === 3) pred = (a + b) >>> 1;
      else if (filter === 4) pred = paethPredictor(a, b, c);
      curr[i] = (x + pred) & 0xff;
    }
    if (channels === 4) {
      rgba.set(curr, y * width * 4);
    } else {
      for (let x = 0; x < width; x += 1) {
        const src = x * 3;
        const dst = (y * width + x) * 4;
        rgba[dst] = curr[src]!;
        rgba[dst + 1] = curr[src + 1]!;
        rgba[dst + 2] = curr[src + 2]!;
        rgba[dst + 3] = 255;
      }
    }
    const swap = prev;
    prev = curr;
    curr = swap;
  }
  return { width, height, data: rgba };
}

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
const image = decodeRgbaPng(page!.png!);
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
  const rebuilt = await nodeResolve(document);
  assert.deepEqual((await paint(rebuilt)).pages[0]!.errors, []);
  assert.equal(
    Object.keys(
      unzipSync((await emit(rebuilt, { embedFonts: mode })).pptx),
    ).filter((path) => path.endsWith(".fntdata")).length,
    parts.length,
  );
}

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
const embedded = unzipSync(
  (await emit(overrides, { embedFonts: "subset" })).pptx,
);
assert.equal(
  Object.keys(embedded).filter((path) => path.endsWith(".fntdata")).length,
  1,
);
assert.doesNotMatch(strFromU8(embedded["ppt/presentation.xml"]!), /<p:bold /);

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
