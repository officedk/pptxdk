import {
  BuildError,
  build,
  breathe,
  codegen,
  emit,
  fade,
  fillColor,
  font,
  importPptx,
  path,
  resolve,
  spin,
} from "@officedk/pptxdk";
import { paintPng } from "@officedk/pptxdk/node";
import { paint } from "@officedk/pptxdk/preview";
import {
  appendJSX,
  Deck,
  expandDocument,
  expandFragment,
} from "@officedk/pptxdk/react";
import { deck, shape, slide } from "@officedk/pptxdk/vanilla";
import React from "react";
import { describe, expect, it } from "vitest";

import { extractPublicTypes } from "../public-type-extractor/extract-public-types.ts";

function canvasDeck() {
  return deck({ width: 1280, height: 720 }).append(
    slide({ id: "options-slide" }).append(
      shape({
        id: "options-shape",
        style: {
          position: "absolute",
          left: 40,
          top: 40,
          width: 120,
          height: 80,
          background: "#2563EB",
        },
      }),
    ),
  );
}

async function outcome(run: () => Promise<unknown>): Promise<"ok" | "error"> {
  try {
    await run();
    return "ok";
  } catch (error) {
    if (error instanceof Error) return "error";
    throw error;
  }
}

describe("public stage options", () => {
  it("routes every extracted option type through a real public entry point", async () => {
    const surface = extractPublicTypes();
    const document = canvasDeck();
    const resolution = await resolve(document);
    const bytes = (await emit(resolution)).pptx;

    const consumers: Readonly<Record<string, () => Promise<unknown>>> = {
      "root:ResolveOptions": () => resolve(document, { capabilities: [] }),
      "root:EmitOptions": () => emit(resolution, { embedFonts: "subset" }),
      "root:BuildOptions": () => build(document),
      "root:PreviewOptions": () => build(document),
      "root:CodegenOptions": async () =>
        codegen(document, { target: "vanilla" }),
      "root:ImportOptions": () => importPptx(new Uint8Array(bytes)),
      "root:FontOptions": async () =>
        font("Option Probe", [], { substitute: true }),
      "root:PathOptions": async () =>
        path("M0 0 L10 10", { viewBox: [10, 10], fillRule: "evenodd" }),
      "root:EffectOptions": async () => fade({ duration: 200 }),
      "root:InstantEffectOptions": async () => fade({ delay: 10 } as never),
      "root:SpinOptions": async () => spin({ duration: 300, by: 180 }),
      "root:BreatheOptions": async () =>
        breathe({ period: 1000, from: "#000000", to: "#FFFFFF" }),
      "root:FillColorOptions": async () =>
        fillColor({ from: "#2563EB", to: "#059669" }),
      "preview:PaintOptions": () => paint(resolution, { pages: [1] }),
      "preview:PreviewOptions": () => paint(resolution, { pages: [1] }),
      "node:PngPaintOptions": () =>
        paintPng(resolution, { dpi: 72, pages: [1] }),
      "node:NodeResolveOptions": () => resolve(document, {}),
      "node:NodeBuildOptions": () => emit(resolution, {}),
      "node:NodePreviewOptions": () => paint(resolution, { pages: [1] }),
      "node:BuildFromSourceOptions": () => build(document),
      "node:PreviewFromSourceOptions": () => paint(resolution, {}),
      "node:ResolveFromSourceOptions": () => resolve(document, {}),
      "react:ExpandDocumentOptions": () =>
        expandDocument(React.createElement(Deck, null), {}),
      "react:ExpandFragmentOptions": () =>
        expandFragment(React.createElement("div"), {}),
      "react:AppendJSXOptions": () =>
        appendJSX(canvasDeck(), React.createElement("div"), {}),
    };

    expect(surface.options).toHaveLength(25);
    expect(Object.keys(consumers)).toHaveLength(25);
    for (const option of surface.options) {
      const key = `${option.module}:${option.typeName}`;
      const consumer = consumers[key];
      expect(consumer, `missing consumer for ${key}`).toBeDefined();
      await outcome(consumer!);
    }
  });

  it("keeps the behavioral contradictions of option values observable", async () => {
    const document = canvasDeck();
    const resolution = await resolve(document);
    const bytes = (await emit(resolution)).pptx;

    await expect(
      resolve(document, { capabilities: [] }),
    ).rejects.toBeInstanceOf(BuildError);

    const react = codegen(document, { target: "react" });
    const vanilla = codegen(document, { target: "vanilla" });
    expect(JSON.stringify(react.files)).not.toBe(JSON.stringify(vanilla.files));

    const onePage = await paint(resolution, { pages: [1] });
    expect(onePage.pages).toHaveLength(1);

    const aborted = AbortSignal.abort(new Error("stop import"));
    await expect(
      importPptx(new Uint8Array(bytes), { signal: aborted }),
    ).rejects.toThrow(/stop import/u);
  });
});
