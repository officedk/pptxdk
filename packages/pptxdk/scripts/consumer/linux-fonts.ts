import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { copyFile, mkdir, readFile, writeFile } from "node:fs/promises";
import { resolve as resolvePath } from "node:path";

import { BuildError, codegen, emit } from "@officedk/pptxdk";
import { paintPng, resolve } from "@officedk/pptxdk/node";
import { paint } from "@officedk/pptxdk/preview";
import {
  deck,
  font,
  slide,
  text,
  type FontReference,
  type TextStyle,
} from "@officedk/pptxdk/vanilla";
import { unzipSync } from "fflate";

await mkdir("installed-fonts");
await copyFile("Jost.ttf", "installed-fonts/Jost 'Book' &\nregular.ttf");
async function useFontDirectory(directory: string) {
  process.env.FONTCONFIG_FILE = resolvePath(directory + ".conf");
  await writeFile(
    process.env.FONTCONFIG_FILE,
    `<fontconfig><dir prefix="relative">${directory}</dir><cachedir prefix="relative">font-cache</cachedir></fontconfig>`,
  );
}
await useFontDirectory("installed-fonts");

const jost = font("Jost*", [{ data: await readFile("Jost.ttf") }]);
function sample(family: FontReference, style?: TextStyle) {
  return deck().append(
    slide({ id: "jost" }).append(
      text("Packed installed font", {
        style: { width: 72, fontFamily: family, ...style },
      }),
    ),
  );
}
const installed = await resolve(sample("Jost*"), { useSystemFonts: true });
const provided = await resolve(sample(jost));
const metrics = installed.report.slides[0]!.objects[0]!.textMetrics;
assert(metrics?.status === "measured");
assert.deepEqual(metrics, provided.report.slides[0]!.objects[0]!.textMetrics);

const [installedSvgPage] = (await paint(installed)).pages;
assert.deepEqual(installedSvgPage!.errors, []);
assert(installedSvgPage!.svg?.includes("<svg"));
assert.equal(installedSvgPage!.svg, (await paint(provided)).pages[0]!.svg);

const [installedPage] = (await paintPng(installed)).pages;
assert.deepEqual(installedPage!.errors, []);
assert(installedPage!.png?.length);
assert.deepEqual(installedPage!.png, (await paintPng(provided)).pages[0]!.png);

for (const embedFonts of ["subset", "full"] as const) {
  const filter = (entry: { name: string }) => entry.name.endsWith(".fntdata");
  const fromFile = unzipSync((await emit(provided, { embedFonts })).pptx, {
    filter,
  });
  const fromSystem = unzipSync((await emit(installed, { embedFonts })).pptx, {
    filter,
  });
  assert.equal(Object.keys(fromFile).length, 1);
  assert.deepEqual(fromSystem, fromFile);
}

// Fontconfig has only the regular face. A nearest family or synthetic style must remain missing.
for (const document of [
  sample("Missing Linux family"),
  sample("Jost*", { fontWeight: 700 }),
  sample("Jost*", { fontStyle: "italic" }),
]) {
  await assert.rejects(
    resolve(document, { useSystemFonts: true }),
    (error: unknown) =>
      error instanceof BuildError &&
      error.diagnostics.some(
        (d) => d.code === "font-unavailable" && d.reason === "missing-resource",
      ),
  );
}

const { files } = codegen(sample("Jost*"), { target: "vanilla" });
const source = files["deck.ts"];
assert(typeof source === "string");
await writeFile("installed.ts", source);
execFileSync(
  process.execPath,
  [
    "node_modules/@officedk/pptxdk/dist/cli.js",
    "build",
    "installed.ts",
    "--use-system-fonts",
    "--out",
    "installed.pptx",
  ],
  { stdio: "inherit" },
);
assert(unzipSync(await readFile("installed.pptx"))["ppt/slides/slide1.xml"]);

// The collection has bold at index zero and regular at index one.
await mkdir("collection-fonts");
await copyFile("Jost.ttc", "collection-fonts/Jost.ttc");
await useFontDirectory("collection-fonts");
const collection = await resolve(sample("Jost*"), { useSystemFonts: true });
assert.deepEqual(collection.report.slides[0]!.objects[0]!.textMetrics, metrics);
assert.equal((await paint(collection)).pages[0]!.svg, installedSvgPage!.svg);
assert.deepEqual(
  (await paintPng(collection)).pages[0]!.png,
  installedPage!.png,
);

process.env.FONTCONFIG_FILE = resolvePath("missing.conf");
await assert.rejects(
  resolve(sample("Jost*"), { useSystemFonts: true }),
  (error: unknown) =>
    error instanceof BuildError &&
    error.diagnostics.some(
      (d) =>
        d.code === "font-unavailable" && d.reason === "system-query-failed",
    ),
);
