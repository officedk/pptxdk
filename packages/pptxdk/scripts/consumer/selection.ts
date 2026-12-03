import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { join } from "node:path";

import {
  BuildError,
  build,
  buildOptionsSchema,
  codegen,
  preview,
  resolve,
  resolveOptionsSchema,
  type ResolveOptions,
} from "@officedk/pptxdk";
import {
  buildFromSource,
  buildFromSourceOptionsSchema,
  nodePreviewOptionsSchema,
  previewFromSource,
  previewFromSourceOptionsSchema,
  previewPng,
  resolveFromSource,
  resolveFromSourceOptionsSchema,
} from "@officedk/pptxdk/node";
import {
  preview as previewSubpath,
  previewOptionsSchema,
} from "@officedk/pptxdk/preview";
import { box, deck, slide, text } from "@officedk/pptxdk/vanilla";

const folder = await mkdtemp(join(process.cwd(), ".selection-"));
try {
  const doc = deck().append(
    slide({ id: "page" }).append(
      box({ id: "container" }).append(
        text("Nested", { id: "title", style: { width: 100, height: 32 } }),
      ),
    ),
  );
  const source = codegen(doc, { target: "vanilla" });
  const entry = join(folder, source.entry);
  const file = source.files[source.entry];
  assert(typeof file === "string");
  await writeFile(entry, file);
  const selections = ["box", "text", "box"] as const;
  for (const schema of [
    buildOptionsSchema,
    resolveOptionsSchema,
    previewOptionsSchema,
    nodePreviewOptionsSchema,
    buildFromSourceOptionsSchema,
    resolveFromSourceOptionsSchema,
    previewFromSourceOptionsSchema,
  ]) {
    for (const options of [
      {},
      { capabilities: undefined },
      { capabilities: [] },
      { capabilities: selections },
    ])
      assert(schema.safeParse(options).success);
    assert(!schema.safeParse({ capabilities: ["unknown"] }).success);
  }
  const stages = [
    (options?: ResolveOptions) => build(doc, options),
    (options?: ResolveOptions) => resolve(doc, options),
    (options?: ResolveOptions) => preview(doc, options),
    (options?: ResolveOptions) => previewSubpath(doc, options),
    (options?: ResolveOptions) => previewPng(doc, options),
    (options?: ResolveOptions) => buildFromSource(entry, options),
    (options?: ResolveOptions) => resolveFromSource(entry, options),
    (options?: ResolveOptions) => previewFromSource(entry, options),
  ];
  for (const stage of stages) {
    for (const options of [
      undefined,
      {},
      { capabilities: undefined },
      { capabilities: selections },
    ]) {
      assert.equal(
        (await stage(options)).slide("page").get("container").get("title").kind,
        "text",
      );
    }
    await assert.rejects(
      stage({ capabilities: ["box"] }),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "missing-capability" &&
        error.diagnostics[0].path ===
          "deck/slide[page]/box[container]/text[title]",
    );
    await assert.rejects(
      stage({ capabilities: ["box", "unknown"] } as never),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.path === "build.capabilities[1]",
    );
  }
} finally {
  await rm(folder, { recursive: true, force: true });
}
