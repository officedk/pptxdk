import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { font } from "@officedk/pptxdk";
import { chart, deck, slide } from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Chart, Deck, Slide } from "../../../adapters.ts";

const data = {
  kind: "shared-categories",
  categories: ["Speed", "Range", "Power", "Lift"],
} as const;
const axes = { category: "angle", value: "radius" } as const;
const props = {
  id: "radar",
  axes: {
    angle: {
      kind: "category",
      gridlines: { color: "#606060" },
      style: { color: "#512D78" },
    },
    radius: {
      kind: "value",
      title: { text: "Score", style: { color: "#236941" } },
      style: { color: "#803426" },
      min: 0,
      max: 4,
      majorUnit: 1,
      gridlines: { color: "#707070" },
    },
  },
  groups: [
    {
      kind: "radar",
      axes,
      data,
      filled: true,
      series: [{ name: "Profile", values: [3, 4, 2, 1], color: "#94D9A3" }],
    },
    {
      kind: "radar",
      axes,
      data,
      markers: true,
      dataLabels: { value: true, style: { color: "#AC125E" } },
      series: [
        {
          name: "Target",
          values: [4, 2, 3, 2],
          line: { color: "#2538AD" },
          marker: { symbol: "diamond", fill: "#DA326C" },
          points: { 1: { marker: { symbol: "circle", fill: "#E09C0D" } } },
        },
      ],
    },
  ],
  style: {
    position: "absolute",
    left: 8,
    top: 8,
    width: 440,
    height: 300,
    fontFamily: font("Jost*", [
      {
        data: readFileSync(
          new URL(
            "../../../../assets/fonts/Jost-400-Book.ttf",
            import.meta.url,
          ),
        ),
      },
    ]),
    fontSize: 11,
  },
} as const;

export const radarScenario: CapabilityScenario = {
  id: "chart-radar-parity",
  capability: "chart",
  description:
    "Filled and marked radar groups share angular categories and one radial value scale.",
  visualCheckpoints: [
    "Four labelled spokes, four concentric polygons, a green profile, a blue closed outline, and marked values.",
  ],
  nativeCheckpoints: [
    "Edit either series in the embedded workbook, save and reopen. Both radar groups retain the same axis pair.",
  ],
  emitOptions: { embedFonts: "subset" },
  jsx: () => (
    <Deck width={460} height={320}>
      <Slide id="profiles">
        <Chart {...props} />
      </Slide>
    </Deck>
  ),
  document: () =>
    deck({ width: 460, height: 320 }).append(
      slide({ id: "profiles" }).append(chart(props)),
    ),
  assert({ validation }) {
    assert.deepEqual(validation.errors, []);
  },
};
export function assertRadarFile(pptx: Uint8Array) {
  const files = unzipSync(pptx);
  const xml = strFromU8(files["ppt/charts/chart1.xml"]!);
  const groups = [
    ...xml.matchAll(/<c:radarChart>([\s\S]*?)<\/c:radarChart>/gu),
  ].map((m) => m[1]!);
  assert.equal(groups.length, 2);
  assert.match(groups[0]!, /<c:radarStyle val="filled"/u);
  assert.match(groups[1]!, /<c:radarStyle val="marker"/u);
  const ids = groups.map((g) =>
    [...g.matchAll(/<c:axId val="(\d+)"/gu)].map((m) => m[1]),
  );
  assert.equal(ids[0]?.length, 2);
  assert.deepEqual(ids[1], ids[0]);
  assert.ok(groups.every((g) => g.includes("Sheet1!$A$2:$A$5")));
  assert.ok(groups[0]!.includes("Sheet1!$B$2:$B$5"));
  assert.ok(groups[1]!.includes("Sheet1!$C$2:$C$5"));
  assert.match(groups[1]!, /<c:dPt><c:idx val="1"\/><c:marker>/u);
  const xlsx = Object.entries(files).find(([key]) => key.endsWith(".xlsx"))![1];
  const sheet = strFromU8(unzipSync(xlsx)["xl/worksheets/sheet1.xml"]!);
  assert.match(sheet, /<c r="B2"[^>]*><v>3<\/v>/u);
  assert.match(sheet, /<c r="C2"[^>]*><v>4<\/v>/u);
}
export function assertRadarPaint(svg: string) {
  for (const color of ["#512D78", "#803426", "#236941"])
    assert.ok(svg.includes(color), `axis text with ${color}`);
  assert.ok(
    svg.includes("#AC125E"),
    "radar value labels use their declared text style",
  );
  assert.equal([...svg.matchAll(/<polygon [^>]*stroke="#707070"/gu)].length, 4);
  assert.equal([...svg.matchAll(/<line [^>]*stroke="#606060"/gu)].length, 4);
  assert.match(svg, /<path d="M[^"]+Z"[^>]*fill="#94D9A3"/u);
  assert.match(svg, /<path d="M[^"]+Z"[^>]*stroke="#2538AD"/u);
  assert.match(svg, /<circle [^>]*fill="#E09C0D"/u);
}
