import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { resolve } from "@officedk/pptxdk";
import { font } from "@officedk/pptxdk";
import { paint } from "@officedk/pptxdk/preview";
import { chart, deck, slide } from "@officedk/pptxdk/vanilla";
import { it } from "vitest";

const jostFont = font("Jost*", [
  {
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

function chartDeck() {
  return deck({ width: 480, height: 320 }).append(
    slide({ id: "contract" }).append(
      chart({
        id: "contract-chart",
        title: "Contract",
        legend: "bottom",
        style: {
          position: "absolute",
          left: 16,
          top: 16,
          width: 448,
          height: 288,
          fontFamily: jostFont,
          fontSize: 11,
        },
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["A", "B"] },
            series: [{ name: "S", values: [1, 2] }],
          },
        ],
      }),
    ),
  );
}

it("paints a resolved chart without emitting a PPTX", async () => {
  const document = chartDeck();
  const resolution = await resolve(document);

  const first = await paint(resolution);
  assert.equal(first.pages.length, 1);
  assert.deepEqual(first.pages[0]?.errors, []);
  assert.ok(first.pages[0]?.svg?.includes("<svg"));

  const second = await paint(resolution);
  assert.deepEqual(second.pages, first.pages);
});
