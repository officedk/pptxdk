import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { BuildError, resolve } from "@officedk/pptxdk";
import { cell, deck, font, row, slide, table } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import {
  tableRejectionScenario,
  tableRichTextBordersAndOversetScenario,
} from "./scenarios.ts";

describe("Table capability acceptance", () => {
  it("runs Table dual-author positive and rejection scenarios through shared runner", async () => {
    const outDir = await mkdtemp(join(tmpdir(), "rp-table-accept-"));
    try {
      for (const scenario of [
        tableRichTextBordersAndOversetScenario,
        tableRejectionScenario,
      ]) {
        const { runs } = await runCapabilityScenario(scenario, {
          outputDir: outDir,
        });
        assert.equal(runs.length, 2);
        assert.deepEqual(
          runs.map((r) => r.author),
          ["jsx", "document"],
        );
      }
    } finally {
      await rm(outDir, { recursive: true, force: true });
    }
  }, 15_000);
});

it("preserves exact font identity and complete missing-glyph characters on Table diagnostics", async () => {
  const missingFont = deck({ width: 960, height: 540 }).append(
    slide({ id: "tbl-missing-bold" }).append(
      table({ id: "t1", columns: ["auto"] }).append(
        row({}).append(
          cell("Quarterly Revenue", {
            style: {
              fontFamily: "UnbundledCorp",
              fontWeight: 700,
              fontStyle: "italic",
              fontSize: 18,
            },
          }),
        ),
      ),
    ),
  );
  await assert.rejects(
    () => resolve(missingFont),
    (error: unknown) => {
      assert(error instanceof BuildError);
      const diagnostic = error.diagnostics[0];
      assert.equal(diagnostic?.code, "font-unavailable");
      if (diagnostic?.code === "font-unavailable") {
        assert.equal(diagnostic.reason, "missing-resource");
        assert.deepEqual(diagnostic.font, {
          family: "UnbundledCorp",
          weight: 700,
          style: "italic",
        });
      }
      return true;
    },
  );

  const jostOnly = font(
    "Jost",
    [
      {
        weight: 400,
        data: readFileSync(
          new URL(
            "../../../../assets/fonts/Jost-400-Book.ttf",
            import.meta.url,
          ),
        ),
      },
    ],
    { substitute: true },
  );
  const twelveMissingChars = [
    "一",
    "二",
    "三",
    "四",
    "五",
    "六",
    "七",
    "八",
    "九",
    "十",
    "百",
    "千",
  ];
  const missingGlyphs = deck({ width: 960, height: 540 }).append(
    slide({ id: "tbl-missing-glyphs" }).append(
      table({ id: "t2", columns: [240] }).append(
        row({}).append(
          cell(twelveMissingChars.join(""), {
            style: { fontFamily: jostOnly, fontSize: 16 },
          }),
        ),
      ),
    ),
  );
  await assert.rejects(
    () => resolve(missingGlyphs),
    (error: unknown) => {
      assert(error instanceof BuildError);
      const diagnostic = error.diagnostics[0];
      assert.equal(diagnostic?.code, "font-unavailable");
      if (diagnostic?.code === "font-unavailable") {
        assert.deepEqual(diagnostic.font, {
          family: "Jost",
          weight: 400,
          style: "normal",
        });
        assert.deepEqual(diagnostic.characters, twelveMissingChars);
      }
      return true;
    },
  );
});
