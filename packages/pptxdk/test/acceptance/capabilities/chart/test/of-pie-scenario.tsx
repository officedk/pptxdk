import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { fade } from "@officedk/pptxdk";
import { font } from "@officedk/pptxdk";
import { chart, deck, slide } from "@officedk/pptxdk/vanilla";
import type { ValidationResult } from "@pptxdk/validation";
import { strFromU8, unzipSync } from "fflate";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Chart, Deck, Slide } from "../../../adapters.ts";

const fontFamily = font("Jost*", [
  {
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);
const categories = [
  "North",
  "Island",
  "North",
  "West",
  "Rural",
  "Tail",
] as const;
const values = [30, 8, null, 18, 7, 13] as const;
const props = (kind: "pieOfPie" | "barOfPie") =>
  ({
    id: kind,
    legend: false,
    enter: fade({ by: "seriesElements", duration: 100 }),
    style: {
      position: "absolute",
      left: 10,
      top: 10,
      width: 620,
      height: 300,
      fontFamily,
      fontSize: 11,
    },
    groups: [
      {
        kind,
        data: { kind: "shared-categories", categories },
        series: [
          {
            name: "Units",
            values,
            points: {
              1: { color: "#C12A30" },
              4: { color: "#426A89" },
              5: {
                color: "#196345",
                explosion: 7,
                dataLabels: { text: "Real tail", style: { color: "#621A38" } },
              },
            },
          },
        ],
        split: { kind: "custom", indices: [1, 4] },
        secondPlotSize: 75,
        gapWidth: 90,
        seriesLines:
          kind === "pieOfPie"
            ? ({ color: "#60408F", width: 2 } as const)
            : false,
        summarySlice: {
          label: "Small markets",
          fill: "#BD3578",
          border: { color: "#19579D", width: 3 },
          dataLabels: { position: "center", style: { color: "#391527" } },
        },
        dataLabels: { category: true },
      },
    ],
  }) as const;
const kinds = ["pieOfPie", "barOfPie"] as const;

export function assertOfPieFile(
  validation: ValidationResult,
  pptx: Uint8Array,
) {
  assert.deepEqual(validation.errors, []);
  const parts = unzipSync(pptx);
  for (const [i, kind] of kinds.entries()) {
    const slide = validation.slides[i]!;
    const native = slide.objects[0]?.chart;
    assert.deepEqual(native?.types, ["ofPieChart"]);
    assert.deepEqual(native.axes, []);
    assert.equal(native.series.length, 1);
    assert.deepEqual(native.series[0]?.values, values);
    assert.deepEqual(native.embeddedWorkbook?.series[0]?.values, values);
    assert.deepEqual(
      native.embeddedWorkbook?.series[0]?.categories,
      categories,
    );
    const ranges = slide.animations?.[0]?.effects.flatMap(({ targetRange }) =>
      targetRange?.type === "chart" && targetRange.step === "ptInSeries"
        ? [[targetRange.seriesIndex, targetRange.categoryIndex]]
        : [],
    );
    assert.deepEqual(ranges, [
      [0, 0],
      [0, 1],
      [0, 2],
      [0, 3],
      [0, 4],
      [0, 5],
    ]);
    const xml = strFromU8(parts[`ppt/charts/chart${i + 1}.xml`]!);
    assert.ok(
      xml.includes(
        `<c:ofPieType val="${kind === "pieOfPie" ? "pie" : "bar"}"/>`,
      ),
    );
    assert.match(
      xml,
      /<c:custSplit><c:secondPiePt val="1"\/><c:secondPiePt val="4"\/><\/c:custSplit>/,
    );
    assert.match(
      xml,
      /<c:dPt><c:idx val="6"\/><c:spPr><a:solidFill><a:srgbClr val="BD3578"/,
    );
    assert.match(
      xml,
      /<c:dLbl><c:idx val="6"\/><c:tx>.*?Small markets.*?<c:dLblPos val="ctr"/s,
    );
    assert.equal(xml.includes("<c:serLines>"), kind === "pieOfPie");
  }
}
export function assertOfPiePaint(svg: string, kind: "pieOfPie" | "barOfPie") {
  const ends = [...svg.matchAll(/<line [^>]*stroke="#60408F"/g)];
  assert.equal(ends.length, kind === "pieOfPie" ? 2 : 0);
  const primary = svg.match(
    /<path d="M([^ "]+) ([^"L]+)L[^"A]+A([^ ]+) [^"]+" fill="#BD3578"[^>]*stroke="#19579D"/,
  );
  assert.ok(primary);
  assert.ok(svg.includes('fill="#391527"'));
  assert.ok(svg.includes('fill="#621A38"'));
  const primaryRadius = Number(primary[3]);
  if (kind === "pieOfPie") {
    const secondary = svg.match(
      /<path d="M([^ "]+) ([^"L]+)L[^"A]+A([^ ]+) [^"]+" fill="#C12A30"/,
    );
    assert.ok(secondary);
    const [cx, cy, r] = secondary.slice(1).map(Number);
    assert.ok(Math.abs(r! / primaryRadius - 0.75) < 1e-5);
    for (const line of ends) {
      const coords = line[0]
        .match(/x1="([^"]+)" y1="([^"]+)" x2="([^"]+)" y2="([^"]+)"/)!
        .slice(1)
        .map(Number);
      const [x1, y1, x2, y2] = coords as [number, number, number, number];
      assert.ok(Math.abs(Math.hypot(x2 - cx!, y2 - cy!) - r!) < 1e-5);
      assert.ok(
        Math.abs((x2 - x1) * (x2 - cx!) + (y2 - y1) * (y2 - cy!)) < 1e-5,
      );
    }
  } else {
    const rects = [
      ...svg.matchAll(
        /<rect x="[^"]+" y="([^"]+)" width="([^"]+)" height="([^"]+)" fill="(#C12A30|#426A89)"/g,
      ),
    ];
    assert.deepEqual(
      rects.map((r) => r[4]),
      ["#C12A30", "#426A89"],
    );
    assert.ok(
      Math.abs(
        Number(rects[0]![1]) + Number(rects[0]![3]) - Number(rects[1]![1]),
      ) < 1e-5,
    );
    assert.ok(
      Math.abs(
        (Number(rects[0]![3]) + Number(rects[1]![3])) / (2 * primaryRadius) -
          0.75,
      ) < 1e-5,
    );
  }
}
export const ofPieScenario: CapabilityScenario = {
  id: "chart-of-pie-parity",
  capability: "chart",
  description:
    "An editable single series is split into a secondary pie or stacked column and one formatted aggregate.",
  visualCheckpoints: [
    "Pink aggregate and green real tail use separate labels. Purple tangents connect only the secondary pie.",
  ],
  nativeCheckpoints: [
    "Edit the source values, then save and reopen both plots with the original six animation slots.",
  ],
  emitOptions: { embedFonts: "subset" },
  jsx: () => (
    <Deck width={640} height={320}>
      {kinds.map((kind) => (
        <Slide key={kind} id={kind}>
          <Chart {...props(kind)} />
        </Slide>
      ))}
    </Deck>
  ),
  document: () =>
    deck({ width: 640, height: 320 }).append(
      ...kinds.map((kind) => slide({ id: kind }).append(chart(props(kind)))),
    ),
  assert({ validation, pptx, preview }) {
    assertOfPieFile(validation, pptx);
    for (const [i, kind] of kinds.entries())
      assertOfPiePaint(preview.pages[i]!.svg!, kind);
  },
  assertRelocatedRebuild: assertOfPieFile,
};
