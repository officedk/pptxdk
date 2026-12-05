import assert from "node:assert/strict";

import { BuildError, CodegenError, codegen, resolve } from "@officedk/pptxdk";
import type { ChartProps } from "@pptxdk/core/capabilities/chart";
import { chart, deck, slide } from "@pptxdk/core/document";
import { describe, it } from "vitest";

const data = { kind: "shared-categories" as const, categories: ["A", "B"] };
const series = [{ name: "S", values: [1, 2] }] as const;

function chartProps(id: string, extra: Record<string, unknown>): ChartProps {
  return {
    id,
    style: {
      position: "absolute",
      left: 10,
      top: 10,
      width: 300,
      height: 200,
    },
    groups: [{ kind: "column", data, series }],
    ...extra,
  } as ChartProps;
}

function chartDeck(id: string, extra: Record<string, unknown>) {
  return deck({ width: 400, height: 300 }).append(
    slide({ id: "rejections" }).append(chart(chartProps(id, extra))),
  );
}

type Rejection = {
  readonly name: string;
  readonly extra: Record<string, unknown>;
  readonly code: string;
};

const rejections: readonly Rejection[] = [
  {
    name: "unequal scatter X and Y observations",
    extra: {
      groups: [
        {
          kind: "scatter",
          data: { kind: "xy" },
          series: [{ name: "S", x: [1, 2], y: [1] }],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "sparse category series values",
    extra: {
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [{ name: "S", values: [1] }],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "radar mixed with a Cartesian group",
    extra: {
      groups: [
        { kind: "radar", data, series },
        { kind: "line", data, series },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "radar spanning missing values",
    extra: {
      groups: [{ kind: "radar", data, series }],
      displayBlanksAs: "span",
    },
    code: "invalid-prop",
  },
  {
    name: "filled radar with series markers",
    extra: {
      groups: [
        {
          kind: "radar",
          filled: true,
          data,
          series: [{ name: "S", values: [1, 2], marker: true }],
        },
      ],
    },
    code: "unknown-prop",
  },
  {
    name: "radar trendlines",
    extra: {
      groups: [
        {
          kind: "radar",
          data,
          series: [
            { name: "S", values: [1, 2], trendlines: [{ type: "linear" }] },
          ],
        },
      ],
    },
    code: "unknown-prop",
  },
  {
    name: "stock price vectors with unequal lengths",
    extra: {
      groups: [
        {
          kind: "stock",
          data,
          high: { name: "H", values: [3, 2] },
          low: { name: "L", values: [1] },
          close: { name: "C", values: [2, 2] },
        },
      ],
    },
    code: "invalid-data",
  },
  {
    name: "stock high below low",
    extra: {
      groups: [
        {
          kind: "stock",
          data,
          high: { name: "H", values: [1, 2] },
          low: { name: "L", values: [3, 1] },
          close: { name: "C", values: [2, 2] },
        },
      ],
    },
    code: "invalid-data",
  },
  {
    name: "of-pie custom split index beyond the source points",
    extra: {
      groups: [
        {
          kind: "pieOfPie",
          data,
          series,
          split: { kind: "custom", indices: [5] },
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "of-pie with Cartesian axes",
    extra: {
      axes: { cat: { kind: "category" }, value: { kind: "value" } },
      groups: [
        {
          kind: "pieOfPie",
          axes: { category: "cat", value: "value" },
          data,
          series,
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "percent data labels on a column chart",
    extra: {
      groups: [
        {
          kind: "column",
          data,
          series: [
            { name: "S", values: [1, 2], dataLabels: { percent: true } },
          ],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "error bars on a pie chart",
    extra: {
      groups: [
        {
          kind: "pie",
          data,
          series: [
            {
              name: "S",
              values: [1, 2],
              errorBars: { type: "fixed", value: 1 },
            },
          ],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "custom error bar vectors with unequal lengths",
    extra: {
      groups: [
        {
          kind: "column",
          data,
          series: [
            {
              name: "S",
              values: [1, 2],
              errorBars: { type: "custom", plus: [1], minus: [1, 1] },
            },
          ],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "trendline on a stacked column group",
    extra: {
      groups: [
        {
          kind: "column",
          stacking: "stacked",
          data,
          series: [
            { name: "S", values: [1, 2], trendlines: [{ type: "linear" }] },
          ],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "exponential trendline over a non-positive value",
    extra: {
      groups: [
        {
          kind: "column",
          data,
          series: [
            {
              name: "S",
              values: [-1, 2],
              trendlines: [{ type: "exponential" }],
            },
          ],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "axis declaring crosses and crossesAt together",
    extra: {
      axes: {
        cat: { kind: "category" },
        value: { kind: "value", crosses: "max", crossesAt: 1 },
      },
      groups: [
        {
          kind: "column",
          axes: { category: "cat", value: "value" },
          data,
          series,
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "fractional category crossesAt",
    extra: {
      axes: {
        cat: { kind: "category", crossesAt: 1.5 },
        value: { kind: "value" },
      },
      groups: [
        {
          kind: "column",
          axes: { category: "cat", value: "value" },
          data,
          series,
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "bestFit labels on a column series",
    extra: {
      groups: [
        {
          kind: "column",
          data,
          series: [
            {
              name: "S",
              values: [1, 2],
              dataLabels: { value: true, position: "bestFit" },
            },
          ],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "X value labels outside scatter charts",
    extra: {
      groups: [
        {
          kind: "column",
          data,
          series: [{ name: "S", values: [1, 2], dataLabels: { xValue: true } }],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "XML 1.0 control character in the chart title",
    extra: { title: { text: "bad\u0001char" } },
    code: "invalid-prop",
  },
  {
    name: "chart style containing textWrap",
    extra: {
      style: {
        position: "absolute",
        left: 10,
        top: 10,
        width: 300,
        height: 200,
        textWrap: "nowrap",
      },
    },
    code: "unknown-prop",
  },
  {
    name: "data table on an axisless pie chart",
    extra: {
      dataTable: true,
      groups: [{ kind: "pie", data, series }],
    },
    code: "invalid-prop",
  },
  {
    name: "data table on a horizontal bar chart",
    extra: {
      dataTable: true,
      groups: [{ kind: "bar", data, series }],
    },
    code: "invalid-prop",
  },
  {
    name: "bubble size representation outside width and area",
    extra: {
      groups: [
        {
          kind: "bubble",
          data: { kind: "xy" },
          sizeRepresents: "bad",
          series: [{ name: "S", x: [1], y: [1], size: [1] }],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "area data point fills",
    extra: {
      groups: [
        {
          kind: "area",
          data,
          series: [
            { name: "S", values: [1, 2], points: { 0: { color: "#FF0000" } } },
          ],
        },
      ],
    },
    code: "invalid-prop",
  },
  {
    name: "bubble size vector shorter than X and Y",
    extra: {
      groups: [
        {
          kind: "bubble",
          data: { kind: "xy" },
          series: [{ name: "S", x: [1, 2], y: [1, 2], size: [1] }],
        },
      ],
    },
    code: "invalid-data",
  },
  {
    name: "unknown chart group kind",
    extra: {
      groups: [{ kind: "histogram", data, series }],
    },
    code: "invalid-prop",
  },
];

describe("chart declaration rejections", () => {
  it("reports located build diagnostics before any PPTX is produced", async () => {
    for (const rejection of rejections) {
      const id = `reject-${rejection.name.replaceAll(" ", "-")}`;
      await assert.rejects(
        () => resolve(chartDeck(id, rejection.extra)),
        (error: unknown) => {
          assert(
            error instanceof BuildError,
            `${rejection.name} should reject with BuildError`,
          );
          assert.ok(
            error.diagnostics.some(
              (diagnostic) =>
                diagnostic.code === rejection.code &&
                diagnostic.path.includes(`chart[${id}]`),
            ),
            `${rejection.name} expected ${rejection.code} on chart[${id}], got ${JSON.stringify(error.diagnostics)}`,
          );
          return true;
        },
      );
    }
  });

  it("reports unexpressible chart values through public source generation", () => {
    const nan = deck({ width: 400, height: 300 }).append(
      slide({ id: "rejections" }).append(
        chart(
          chartProps("codegen-nan", {
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [{ name: "S", values: [1, Number.NaN] }],
              },
            ],
          }),
        ),
      ),
    );
    assert.throws(
      () => codegen(nan, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0].path.includes("series[0].values[1]"),
    );

    const unknownProp = chart(
      chartProps("codegen-unknown", { bogus: true }) as never,
    );
    assert.throws(
      () =>
        codegen(
          deck({ width: 400, height: 300 }).append(
            slide({ id: "rejections" }).append(unknownProp),
          ),
          { target: "react" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0].path.includes("@bogus"),
    );
  });
});
