import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { describe, it } from "vitest";

import { chartCapability } from "#/capabilities/chart/entry.ts";
import { footerPlaceholderCapability } from "#/capabilities/footer-placeholder/entry.ts";
import { mastersCapability } from "#/capabilities/masters/entry.ts";
import { notesCapability } from "#/capabilities/notes/entry.ts";
import { shapeCapability } from "#/capabilities/shape/entry.ts";
import { isHarfBuzzSubsetLoaded } from "#/capabilities/shared/font/font-subset.ts";
import { font } from "#/capabilities/shared/font/font.ts";
import { tableCapability } from "#/capabilities/table/entry.ts";
import { textCapability } from "#/capabilities/text/entry.ts";
import {
  cell,
  chart,
  deck,
  notes,
  row,
  shape,
  slide,
  slideLayout,
  slideMaster,
  table,
  text,
} from "#/document/document.ts";
import { createResolver } from "#/document/stages.ts";

const hebrewVariableBytes = new Uint8Array(
  readFileSync(new URL("./assets/fonts/NotoSansHebrew.ttf", import.meta.url)),
);

describe("Variable font resolve async prewarm", () => {
  it("prewarms HarfBuzz WASM asynchronously in prepareRunFonts across explicit and queried variable fonts without synchronous WebAssembly.Module", async () => {
    const originalModule = WebAssembly.Module;
    const originalInstantiate = WebAssembly.instantiate;
    let instantiateCalls = 0;
    WebAssembly.Module = function ForbiddenSyncWasmCompile() {
      throw new RangeError(
        "WebAssembly.Module() synchronous compilation is forbidden",
      );
    } as unknown as typeof WebAssembly.Module;
    WebAssembly.instantiate = (async (
      ...args: Parameters<typeof WebAssembly.instantiate>
    ) => {
      instantiateCalls += 1;
      return originalInstantiate(...args);
    }) as typeof WebAssembly.instantiate;

    try {
      const variableLatin = font(
        "Explicit Variable",
        [{ data: hebrewVariableBytes }],
        { substitute: true },
      );
      const resolveAll = createResolver([
        textCapability,
        shapeCapability,
        tableCapability,
        notesCapability,
        mastersCapability,
        footerPlaceholderCapability,
        chartCapability,
      ]);

      const doc = deck({ width: 640, height: 360 }).append(
        slideMaster({
          id: "m1",
          headerFooter: { footer: true },
          footerPlaceholders: {
            footer: { style: { fontFamily: variableLatin, fontWeight: 500 } },
          },
        }).append(slideLayout({ id: "l1", name: "Main" })),
        slide({
          id: "s1",
          footer: "שלום",
        }).append(
          text("שלום", {
            id: "t-auto",
            style: {
              position: "absolute",
              left: 16,
              top: 16,
              width: 180,
              height: "auto",
              fontFamily: variableLatin,
              fontWeight: 500,
            },
          }),
          text("שלום", {
            id: "t-ea",
            style: {
              position: "absolute",
              left: 16,
              top: 80,
              width: 180,
              height: 40,
              fontFamily: variableLatin,
              eastAsianFontFamily: variableLatin,
              fontWeight: 700,
            },
          }),
          text("שלום", {
            id: "t-queried",
            style: {
              position: "absolute",
              left: 16,
              top: 130,
              width: 180,
              height: "auto",
              fontFamily: "Noto Sans Hebrew Thin",
              fontWeight: 600,
            },
          }),
          shape("שלום", {
            id: "sh1",
            style: {
              position: "absolute",
              left: 220,
              top: 16,
              width: 160,
              height: 40,
              fontFamily: variableLatin,
              fontWeight: 600,
            },
          }),
          table({
            id: "tbl1",
            columns: [120],
            style: {
              position: "absolute",
              left: 220,
              top: 80,
              width: 120,
              fontFamily: variableLatin,
              fontWeight: 500,
            },
          }).append(row({ style: { height: 30 } }).append(cell("שלום"))),
          chart({
            id: "cht1",
            style: {
              position: "absolute",
              left: 380,
              top: 16,
              width: 220,
              height: 160,
              fontFamily: variableLatin,
              fontWeight: 500,
            },
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["Q1"] },
                series: [{ name: "S1", values: [1] }],
              },
            ],
          }),
          notes("שלום", {
            style: { fontFamily: variableLatin, fontWeight: 500 },
          }),
        ),
      );

      const variableProvider = async (requested: {
        readonly family: string;
      }) =>
        requested.family === "Noto Sans Hebrew Thin"
          ? [hebrewVariableBytes]
          : [];
      const queriedOnlyDoc = deck({ width: 640, height: 360 }).append(
        slide({ id: "s0" }).append(
          text("שלום", {
            id: "t-provider-only",
            style: {
              position: "absolute",
              left: 16,
              top: 16,
              width: 180,
              height: "auto",
              fontFamily: "Noto Sans Hebrew Thin",
              fontWeight: 600,
            },
          }),
        ),
      );
      assert.equal(isHarfBuzzSubsetLoaded(), false);
      const queriedOnlyResolution = await resolveAll(queriedOnlyDoc, {
        fonts: [variableProvider],
      });
      assert.equal(isHarfBuzzSubsetLoaded(), true);
      assert.ok(instantiateCalls >= 1);
      assert.equal(
        queriedOnlyResolution.slide("s0").get("t-provider-only").textMetrics
          ?.status,
        "measured",
      );
      const resolution = await resolveAll(doc, { fonts: [variableProvider] });
      const callsAfterFirst = instantiateCalls;
      await resolveAll(doc, { fonts: [variableProvider] });
      assert.equal(instantiateCalls, callsAfterFirst);
      assert.equal(
        resolution.slide("s1").get("t-auto").textMetrics?.status,
        "measured",
      );
      assert.equal(
        resolution.slide("s1").get("t-queried").textMetrics?.status,
        "measured",
      );
      assert.ok(
        resolution.report.fonts.some(
          (entry) =>
            entry.family === "Explicit Variable" &&
            entry.weight === 500 &&
            entry.hasResource,
        ),
      );
      assert.ok(
        resolution.report.fonts.some(
          (entry) =>
            entry.family === "Noto Sans Hebrew Thin" &&
            entry.weight === 600 &&
            entry.hasResource,
        ),
      );
    } finally {
      WebAssembly.Module = originalModule;
      WebAssembly.instantiate = originalInstantiate;
    }
  });
});
