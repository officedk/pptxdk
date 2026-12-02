import assert from "node:assert/strict";

import { chartCapability } from "@pptxdk/core/capabilities/chart";
import { chart, deck, slide } from "@pptxdk/core/document";
import { createImporter, createResolver, emit } from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, unzipSync } from "fflate";
import { it } from "vitest";

const data = { kind: "shared-categories", categories: ["A", "B", "C", "D"] } as const;
const series = [{ name: "Units", values: [4, 1, 3, 2] }] as const;

it("writes one editable axisless series with the requested secondary plot and split rule", async () => {
  const variants = [
    { kind: "pieOfPie", split: {kind: "auto"} },
    { kind: "barOfPie", split: {kind: "position", count: 2} },
    { kind: "pieOfPie", split: {kind: "value", threshold: 3} },
    { kind: "barOfPie", split: {kind: "percent", threshold: 30} },
    { kind: "pieOfPie", split: {kind: "custom", indices: [0, 2]} },
  ] as const;
  const resolve = createResolver([chartCapability]);
  const doc = deck().append(...variants.map((v,i) => slide({id: `split-${i}`}).append(chart({groups: [{...v, data, series, gapWidth: 80, secondPlotSize: 65}]}))));
  const parts = unzipSync((await emit(await resolve(doc))).pptx);
  const nativeSplit = [undefined, "pos", "val", "percent", "cust"];
  for (const [i, variant] of variants.entries()) {
    const xml = strFromU8(parts[`ppt/charts/chart${i+1}.xml`]!);
    assert.match(xml, /<c:ofPieChart>/);
    assert.ok(xml.includes(`<c:ofPieType val="${variant.kind === "pieOfPie" ? "pie" : "bar"}"/>`));
    assert.equal(xml.match(/<c:splitType val="([^"]+)"/)?.[1], nativeSplit[i]);
    assert.equal(xml.match(/<c:splitPos val="([^"]+)"/)?.[1], [undefined,"2","3","30",undefined][i]);
    if (i === 4) assert.match(xml, /<c:custSplit><c:secondPiePt val="0"\/><c:secondPiePt val="2"\/><\/c:custSplit>/);
    assert.match(xml, /<c:secondPieSize val="65"\/>/);
    assert.match(xml, /<c:gapWidth val="80"\/>/);
    assert.equal(xml.match(/<c:ser>/g)?.length, 1);
    assert.doesNotMatch(xml, /<c:(?:catAx|valAx|firstSliceAng)\b/);
  }
});

it("recovers the native summary style and label at index N separately from the final source point", async () => {
  const resolve = createResolver([chartCapability]);
  const native = await emit(await resolve(deck().append(slide({id:"summary"}).append(chart({groups:[{
    kind:"pieOfPie", data, series:[{...series[0],points:{3:{color:"#102030", explosion:9}}}],
    split:{kind:"custom",indices:[0,2]}, summarySlice:{label:"Long tail",fill:"#BD3578",border:{color:"#115599",width:3},dataLabels:{position:"center"}},
    seriesLines:false,
  }]})))));
  const imported = await createImporter([chartCapability])(native.pptx);
  assert.deepEqual(imported.report.diagnostics.filter(d=>d.disposition==="omitted"),[]);
  const rebuilt = await emit(await resolve(imported.document));
  for(const pptx of [native.pptx,rebuilt.pptx]){
    const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
    assert.match(xml, /<c:dPt><c:idx val="3"\/><c:explosion val="9"\/>/);
    assert.match(xml, /<c:dPt><c:idx val="4"\/><c:spPr><a:solidFill><a:srgbClr val="BD3578"/);
    assert.match(xml, /<c:dLbl><c:idx val="4"\/><c:tx>.*?Long tail.*?<c:dLblPos val="ctr"/s);
    assert.match(xml, /<a:srgbClr val="115599"/);
    assert.doesNotMatch(xml, /<c:serLines\b/);
    assert.deepEqual((await validatePptx(pptx)).errors,[]);
  }
});
