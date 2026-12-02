import assert from "node:assert/strict";
import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { chart, deck, slide } from "@pptxdk/core/document";
import { createResolver, emit } from "@pptxdk/core/stages";
import { strFromU8, unzipSync } from "fflate";
import { it } from "vitest";

const data = { kind: "shared-categories", categories: ["North", "East", "South", "West"] } as const;
const series = [{ name: "Base", values: [2, 4, 3, 1] }] as const;

it("emits radar styles over one editable category and value axis pair", async () => {
  const groups = [
    { kind: "radar", filled: true, data, series },
    { kind: "radar", markers: true, data, series },
    { kind: "radar", data, series },
  ] as const;
  const resolve = createResolver([chartCapability]);
  const doc = deck({ width: 480, height: 320 }).append(slide({id: "radar"}).append(chart({ groups, style: { width: 360, height: 280 } })));
  const result = await emit(await resolve(doc));
  const xml = strFromU8(unzipSync(result.pptx)["ppt/charts/chart1.xml"]!);
  assert.deepEqual([...xml.matchAll(/<c:radarStyle val="([^"]+)"/g)].map(m => m[1]), ["filled","marker","standard"]);
  assert.equal(xml.match(/<c:catAx>/g)?.length,1);
  assert.equal(xml.match(/<c:valAx>/g)?.length,1);
});
