import assert from "node:assert/strict";

import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { chart, deck, slide } from "@pptxdk/core/document";
import {BuildError} from "@pptxdk/core/kernel";
import { createResolver, emit } from "@pptxdk/core/stages";
import { strFromU8, unzipSync } from "fflate";
import { it } from "vitest";

const hlc = {
  kind: "stock",
  data: { kind: "shared-categories", categories: ["M", "T", "W"] },
  close: { name: "Settlement", values: [13, null, 11] },
  low: { name: "Floor", values: [10, null, 9] },
  high: { name: "Ceiling", values: [15, null, 12] },
} as const;

it("writes high, low and close in price order while preserving a closed market day", async () => {
  const doc = deck({width: 480, height: 320}).append(slide({id:"prices"}).append(chart({
    groups:[hlc], style: {width:420, height:280}
  })));
  const result = await emit(await createResolver([chartCapability])(doc));
  const xml = strFromU8(unzipSync(result.pptx)["ppt/charts/chart1.xml"]!);
  assert.match(xml, /<c:stockChart>/u);
  assert.deepEqual([...xml.matchAll(/<c:tx><c:strRef>.*?<c:v>(.*?)<\/c:v>/gu)].map(m=>m[1]), ["Ceiling", "Floor", "Settlement"]);
  assert.equal(xml.match(/<c:ptCount val="3"\/><c:pt idx="0"><c:v>\d+<\/c:v><\/c:pt><c:pt idx="2">/gu)?.length,3);
  assert.match(xml, /<c:hiLowLines\/>/u);
  assert.match(xml, /<c:symbol val="dot"\/>/u);
  assert.doesNotMatch(xml, /<c:upDownBars>/u);
});

it("rejects partial or inconsistent market observations with invalid-data", async () => {
  const resolve = createResolver([chartCapability]);
  for (const patch of [
    {high:{...hlc.high, values:[null,null,12]}},
    {low:{...hlc.low, values:[16,null,9]}},
    {close:{...hlc.close, values:[16,null,11]}},
    {open:{name:"Opening", values:[9,null,11]}},
    {open:{name:"Opening", values:[null,null,11]}},
  ]) {
    const doc = deck({width:480,height:320}).append(slide({id:"prices"}).append(chart({groups:[{...hlc,...patch}],style:{width:420,height:280}})));
    await assert.rejects(resolve(doc), (error:unknown)=>{assert.ok(error instanceof BuildError); assert.equal(error.diagnostics[0]?.code,"invalid-data");return true;});
  }
});
