import assert from "node:assert/strict";

import type { ChartLegendEntryConfig } from "@officedk/pptxdk/react";
import {
  box,
  chart,
  deck,
  defineSlideLayout,
  group,
  shape,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
import { BuildError } from "@pptxdk/core/kernel";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, unzipSync } from "fflate";
import { describe, it } from "vitest";

import { build } from "../../../test-helpers.ts";

type StyleOf<T> = T extends { readonly style?: infer S }
  ? NonNullable<S>
  : never;

// Object spread composition must type-check for every container style and legend entry.
const boxBase: StyleOf<Parameters<typeof box>[0]> = {
  display: "flex",
  gap: 8,
  padding: 4,
};
const boxOverride: Partial<StyleOf<Parameters<typeof box>[0]>> = { gap: 12 };
const boxStyle: StyleOf<Parameters<typeof box>[0]> = {
  ...boxBase,
  ...boxOverride,
};

const groupBase: StyleOf<Parameters<typeof group>[0]> = {
  display: "flex",
  rowGap: 6,
};
const groupOverride: Partial<StyleOf<Parameters<typeof group>[0]>> = {
  columnGap: 10,
};
const groupStyle: StyleOf<Parameters<typeof group>[0]> = {
  ...groupBase,
  ...groupOverride,
};

const slideBase: StyleOf<Parameters<typeof slide>[0]> = {
  display: "flex",
  gap: 4,
};
const slideOverride: Partial<StyleOf<Parameters<typeof slide>[0]>> = { gap: 6 };
const slideStyle: StyleOf<Parameters<typeof slide>[0]> = {
  ...slideBase,
  ...slideOverride,
};

const masterBase: StyleOf<Parameters<typeof slideMaster>[0]> = {
  display: "flex",
  gap: 2,
};
const masterOverride: Partial<StyleOf<Parameters<typeof slideMaster>[0]>> = {
  gap: 3,
};
const masterStyle: StyleOf<Parameters<typeof slideMaster>[0]> = {
  ...masterBase,
  ...masterOverride,
};

const layoutBase: StyleOf<Parameters<typeof defineSlideLayout>[0]> = {
  display: "flex",
  gap: 2,
};
const layoutOverride: Partial<
  StyleOf<Parameters<typeof defineSlideLayout>[0]>
> = {
  gap: 4,
};
const layoutStyle: StyleOf<Parameters<typeof defineSlideLayout>[0]> = {
  ...layoutBase,
  ...layoutOverride,
};

const layoutDefinition = defineSlideLayout({
  id: "layout",
  name: "Layout",
  type: "blank",
  style: layoutStyle,
});

const entryBase: ChartLegendEntryConfig = { hidden: false };
const entryOverride: Partial<ChartLegendEntryConfig> = {
  style: { color: "#12ACD5" },
};
const legendEntry: ChartLegendEntryConfig = {
  ...entryBase,
  ...entryOverride,
};

const data = {
  kind: "shared-categories",
  categories: ["North", "South"],
} as const;
const series = [{ name: "Observed", values: [2, 4] }];
const groups = [{ kind: "column", data, series }] as const;

describe("flat container style and legend entry composition", () => {
  it("builds a deck whose container styles and legend entries come from object spreads", async () => {
    const result = await build(
      deck({ width: 480, height: 270 }).append(
        slideMaster({
          id: "master",
          name: "Master",
          style: masterStyle,
        }).append(slideLayout(layoutDefinition)),
        slide({
          id: "page",
          layout: layoutDefinition,
          style: slideStyle,
        }).append(
          box({ id: "container", style: boxStyle }).append(
            group({ id: "members", style: groupStyle }).append(
              shape({ id: "member", style: { width: 40, height: 40 } }),
            ),
          ),
        ),
      ),
    );
    const file = await validatePptx(result.pptx);
    assert.deepEqual(file.errors, []);
  });

  it("rejects block display combined with gap tracks on every container", async () => {
    const invalid = { display: "block", gap: 8 } as const;
    const cases: readonly (readonly [string, () => unknown])[] = [
      [
        "box",
        () =>
          deck().append(
            slide({ id: "s" }).append(box({ id: "b", style: invalid })),
          ),
      ],
      [
        "group",
        () =>
          deck().append(
            slide({ id: "s" }).append(group({ id: "g", style: invalid })),
          ),
      ],
      ["slide", () => deck().append(slide({ id: "s", style: invalid }))],
      [
        "slideMaster",
        () => deck().append(slideMaster({ id: "m", style: invalid })),
      ],
      [
        "slideLayout",
        () =>
          deck().append(
            slideMaster({ id: "m" }).append(
              slideLayout(
                defineSlideLayout({
                  id: "bad-layout",
                  type: "blank",
                  style: invalid,
                }),
              ),
            ),
          ),
      ],
    ];
    for (const [label, make] of cases) {
      await assert.rejects(
        async () => build(make() as never),
        (error: unknown) => {
          assert.ok(error instanceof BuildError, label);
          assert.equal(
            error.diagnostics[0]?.code,
            "invalid-style",
            label + ": " + JSON.stringify(error.diagnostics),
          );
          return true;
        },
        label,
      );
    }
  });

  it("writes a legend entry style next to hidden: false and rejects combinations OOXML cannot express", async () => {
    const result = await build(
      deck({ width: 480, height: 320 }).append(
        slide({ id: "chart-page" }).append(
          chart({
            groups,
            style: { width: 420, height: 280 },
            legend: {
              position: "bottom",
              entries: { 0: legendEntry, 1: { hidden: true } },
            },
          }),
        ),
      ),
    );
    const chartXml = strFromU8(
      unzipSync(result.pptx)["ppt/charts/chart1.xml"]!,
    );
    const styled =
      /<c:legendEntry>[\s\S]*?<c:idx val="0"[\s\S]*?<\/c:legendEntry>/u.exec(
        chartXml,
      )?.[0];
    assert.ok(styled !== undefined, "legend entry 0 must be written");
    assert.ok(
      styled.includes("<c:txPr>"),
      "hidden: false with style keeps txPr",
    );
    assert.ok(styled.includes("12ACD5"), "legend entry style reaches the file");
    assert.ok(
      !styled.includes("<c:delete"),
      "styled entry must not be deleted",
    );
    const deleted =
      /<c:legendEntry>[\s\S]*?<c:idx val="1"[\s\S]*?<\/c:legendEntry>/u.exec(
        chartXml,
      )?.[0];
    assert.ok(deleted?.includes("<c:delete"), "hidden: true stays deleted");

    for (const [label, entry] of [
      ["hidden with style", { hidden: true, style: { color: "#12ACD5" } }],
      ["empty entry", {}],
    ] as const) {
      await assert.rejects(
        async () =>
          build(
            deck({ width: 480, height: 320 }).append(
              slide({ id: "bad-page" }).append(
                chart({
                  groups,
                  style: { width: 420, height: 280 },
                  legend: { position: "bottom", entries: { 0: entry } },
                }),
              ),
            ),
          ),
        (error: unknown) => {
          assert.ok(error instanceof BuildError, label);
          const diagnostic = error.diagnostics[0];
          assert.equal(
            diagnostic?.code,
            "invalid-prop",
            label + ": " + JSON.stringify(error.diagnostics),
          );
          assert.equal(diagnostic?.field, "legend.entries.0", label);
          assert.match(String(diagnostic?.message), /legend entry/iu, label);
          return true;
        },
        label,
      );
    }
  });
});
