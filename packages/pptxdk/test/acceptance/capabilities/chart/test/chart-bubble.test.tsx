import assert from "node:assert/strict";
import {readFileSync} from "node:fs";

import { chart, deck, font, slide } from "@pptxdk/core/document";
import { BuildError } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { it } from "vitest";

it("rejects unequal X, Y and size vectors with an invalid-data diagnostic", async () => {
  const doc = deck({ width: 480, height: 320 }).append(slide({ id: "bubble" }).append(chart({
    groups: [{ kind: "bubble", data: { kind: "xy" }, series: [{ name: "Samples", x: [1], y: [2], size: [] }] }],
  })));
  await assert.rejects(createResolver([chartCapability])(doc), (error: unknown) => {
    assert.ok(error instanceof BuildError);
    assert.equal(error.diagnostics[0]?.code, "invalid-data", JSON.stringify(error.diagnostics));
    return true;
  });
});

it("binds signed bubble sizes to a third worksheet column in a shared XY plot", async () => {
  const { build } = await import("../../../test-helpers.ts");
  const { strFromU8, unzipSync } = await import("fflate");
  const result = await build(deck({ width: 480, height: 320 }).append(slide({ id: "sizes" }).append(chart({
    groups: [
      { kind: "scatter", data: { kind: "xy" }, series: [{ name: "Reference", x: [1], y: [2] }] },
      { kind: "bubble", data: { kind: "xy" }, bubbleScale: 150, sizeRepresents: "width", showNegativeBubbles: true, series: [{ name: "Samples", x: [1, 2, 3], y: [2, 4, 6], size: [-4, null, 9], invertIfNegative: true }] },
    ],
  }))));
  const parts = unzipSync(result.pptx);
  const xml = strFromU8(parts["ppt/charts/chart1.xml"]!);
  const bubble = xml.split("<c:bubbleChart>")[1]?.split("</c:bubbleChart>")[0];
  assert.ok(bubble);
  assert.match(bubble, /<c:bubbleSize>.*?\$F\$2:\$F\$4.*?<c:pt idx="0"><c:v>-4<\/c:v>.*?<c:pt idx="2"><c:v>9<\/c:v>/u);
  const workbook = unzipSync(parts[Object.keys(parts).find(key => key.endsWith(".xlsx"))!]!);
  const sheet = strFromU8(workbook["xl/worksheets/sheet1.xml"]!);
  assert.match(sheet, /<c r="F2"><v>-4<\/v><\/c>/u);
  assert.match(sheet, /<c r="F4"><v>9<\/v><\/c>/u);
  assert.doesNotMatch(sheet, /<c r="F3"/u);
});

it("scales visible bubble area or diameter and outlines negative sizes", async () => {
  const { preview } = await import("../../../test-helpers.ts");
  for (const [sizeRepresents, scale, negatives, expectedRatio] of [
    ["area", 100, false, 2], ["width", 100, true, 4], ["width", 0, true, 0],
  ] as const) {
    const result = await preview(deck({width:480,height:320}).append(slide({id:"plot"}).append(chart({
      legend: false, style: { fontFamily: font("Jost*", [{weight:400,data:readFileSync(new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url))}]), position: "absolute", left: 10, top: 10, width: 460, height: 300 },
      groups: [{ kind: "bubble", data: { kind: "xy" }, sizeRepresents, bubbleScale: scale, showNegativeBubbles: negatives,
        series: [{ name: "Circles", color: "#BB1155", x: [1, 2, 3, null, 5, 6, 7], y: [1, 2, 3, 4, null, 6, 7], size: [1, 4, -4, 4, 4, null, 0] }],
      }],
    }))));
    assert.deepEqual(result.pages[0]?.errors, []);
    const circles = [...(result.pages[0]?.svg ?? "").matchAll(/<circle\b[^>]+>/gu)].map(([tag]) => tag);
    assert.equal(circles.length, scale === 0 ? 0 : negatives ? 3 : 2);
    if (scale === 0) continue;
    const radii = circles.map(tag => Number(tag.match(/\br="([^"]+)"/u)?.[1]));
    assert.ok(radii[0]! > 0);
    assert.ok(Math.abs(radii[1]! / radii[0]! - expectedRatio) < 0.001);
    if (negatives) {
      assert.equal(radii[1], radii[2]);
      assert.match(circles[2]!, /fill="#FFFFFF"/iu);
      assert.match(circles[2]!, /stroke="#BB1155"/iu);
    }
  }
});
