import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { build, preview } from "@officedk/pptxdk";
import type { ChartProps } from "@officedk/pptxdk/react";
import { chart, deck, font, slide } from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";
import { it } from "vitest";

const data = {
  kind: "shared-categories",
  categories: ["North", "South", "East"],
} as const;
const series = [{ name: "Observed", values: [2, 4, 3] }];
const xy = { name: "Observed", x: [1, 2, 3], y: [2, 4, 3] };
const fontFamily = font("Jost*", [
  {
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const groups = [
  { kind: "line", data, series },
  { kind: "column", data, series },
  { kind: "bar", data, series },
  { kind: "radar", data, series },
  { kind: "scatter", data: { kind: "xy" }, series: [xy] },
  {
    kind: "bubble",
    data: { kind: "xy" },
    series: [{ ...xy, size: [2, 3, 4] }],
  },
] as const;

it("writes the same default series legend in both editors and paints point entries only for single-series variation", async () => {
  const document = deck({ width: 440, height: 310 });
  const checks: {
    vary: boolean | undefined;
    pointLegend: boolean;
    kind: string;
  }[] = [];
  function add(
    props: ChartProps,
    kind: string,
    vary: boolean | undefined,
    pointLegend: boolean,
  ) {
    document.append(
      slide({ id: "page-" + checks.length }).append(
        chart({
          ...props,
          style: { width: 420, height: 280, fontFamily },
          legend: {
            position: "bottom",
            entries: {
              1: { hidden: true },
              2: { style: { color: "#12ACD5" } },
            },
          },
        }),
      ),
    );
    checks.push({ kind, vary, pointLegend });
  }
  for (const group of groups) {
    add({ groups: [group] }, group.kind, undefined, false);
    add({ groups: [{ ...group, varyColors: true }] }, group.kind, true, true);
  }
  add(
    { groups: [{ kind: "area", data, series, varyColors: true }] },
    "area",
    true,
    false,
  );
  add(
    {
      groups: [{ kind: "radar", data, series, filled: true, varyColors: true }],
    },
    "filled radar",
    true,
    false,
  );
  add(
    {
      groups: [
        { kind: "radar", data, series, markers: true, varyColors: true },
      ],
    },
    "marker radar",
    true,
    true,
  );
  add(
    {
      groups: [
        {
          kind: "radar",
          data,
          series: [
            {
              name: "Observed",
              values: [2, 4, 3],
              line: { color: "#215289", width: 3 },
              points: { 2: { color: "#E91B75" } },
            },
          ],
          varyColors: true,
        },
      ],
    },
    "styled radar",
    true,
    true,
  );
  const axes = { category: "category", value: "value" } as const;
  add(
    {
      axes: { category: { kind: "category" }, value: { kind: "value" } },
      groups: [
        { kind: "column", axes, data, series, varyColors: true },
        { kind: "line", axes, data, series },
      ],
    },
    "combo",
    true,
    false,
  );
  const { pptx } = await build(document);
  const parts = unzipSync(pptx);
  const { pages } = await preview(document);
  for (const [index, { kind, vary, pointLegend }] of checks.entries()) {
    const xml = strFromU8(parts[`ppt/charts/chart${index + 1}.xml`]!);
    assert.ok(xml.includes(`<c:varyColors val="${vary ? 1 : 0}"/>`), kind);
    assert.deepEqual(pages[index]?.errors, []);
    const svg = pages[index]?.svg ?? "";
    assert.equal(svg.includes("#12ACD5"), pointLegend, kind);
    if (kind === "styled radar") {
      assert.match(svg, /<path [^>]*stroke="#E91B75"[^>]*stroke-width="3"/iu);
      assert.match(svg, /<line [^>]*stroke="#E91B75"/iu);
    }
    if (kind === "marker radar")
      assert.match(svg, /<path d="M[^"]+L[^"]+L[^"]+Z" fill="#9BBB59"/iu);
    if (kind === "radar" && pointLegend)
      assert.match(svg, /<path [^>]*stroke="#9BBB59"/iu);
  }
});
