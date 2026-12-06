import assert from "node:assert/strict";

import { BuildError, resolve } from "@officedk/pptxdk";
import type { CommonNode } from "@officedk/pptxdk";
import { box, deck, slide } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

async function expectLayoutStyleError(
  document: CommonNode,
  expected: {
    readonly pathIncludes: string;
    readonly field: string;
  },
): Promise<void> {
  await assert.rejects(
    () => resolve(document),
    (error: unknown) => {
      assert(error instanceof BuildError, "expected a typed BuildError");
      const diagnostic = error.diagnostics.find(
        (entry) => entry.field === expected.field,
      );
      assert.ok(
        diagnostic !== undefined,
        `expected field ${expected.field}, got ${JSON.stringify(error.diagnostics)}`,
      );
      assert.equal(diagnostic.code, "invalid-style");
      assert.ok(
        diagnostic.path.includes(expected.pathIncludes),
        `expected path to include ${expected.pathIncludes}, got ${diagnostic.path}`,
      );
      return true;
    },
  );
}

function singleBoxDocument(style: Record<string, unknown>): CommonNode {
  return deck({ width: 320, height: 180 }).append(
    slide({ id: "s1" }).append(box({ id: "target", style })),
  );
}

describe("cross-mode layout style contracts", () => {
  it("rejects flex-only container properties on block and hidden containers", async () => {
    for (const style of [
      { flexDirection: "row" },
      { display: "block", flexDirection: "row" },
      { display: "block", flexWrap: "wrap" },
      { display: "block", justifyContent: "center" },
      { display: "block", alignItems: "center" },
      { display: "block", alignContent: "center" },
      { display: "none", flexDirection: "row" },
    ] as const) {
      for (const key of Object.keys(style)) {
        if (key === "display") continue;
        await expectLayoutStyleError(singleBoxDocument(style), {
          pathIncludes: "box[target]",
          field: `style.${key}`,
        });
      }
    }
  });

  it("rejects grid-only container properties on block and flex containers", async () => {
    for (const style of [
      { gridTemplateColumns: "1fr" },
      { display: "block", gridTemplateRows: "1fr" },
      { display: "block", gridAutoRows: "auto" },
      { display: "block", justifyItems: "center" },
      { display: "flex", gridTemplateColumns: "1fr" },
      { display: "flex", gridTemplateRows: "1fr" },
      { display: "flex", gridAutoRows: "auto" },
      { display: "flex", justifyItems: "center" },
    ] as const) {
      for (const key of Object.keys(style)) {
        if (key === "display") continue;
        await expectLayoutStyleError(singleBoxDocument(style), {
          pathIncludes: "box[target]",
          field: `style.${key}`,
        });
      }
    }
  });

  it("rejects flex-only container properties on grid containers", async () => {
    for (const style of [
      { display: "grid", flexDirection: "row" },
      { display: "grid", flexWrap: "wrap" },
      { display: "grid", justifyContent: "center" },
    ] as const) {
      for (const key of Object.keys(style)) {
        if (key === "display") continue;
        await expectLayoutStyleError(singleBoxDocument(style), {
          pathIncludes: "box[target]",
          field: `style.${key}`,
        });
      }
    }
  });

  it("rejects flex item properties outside flex parents", async () => {
    for (const parentStyle of [
      {},
      { display: "block" },
      { display: "grid", gridTemplateColumns: "1fr" },
    ] as const) {
      for (const key of [
        "flex",
        "flexGrow",
        "flexShrink",
        "flexBasis",
      ] as const) {
        const childStyle = { [key]: key === "flexBasis" ? "auto" : 1 };
        await expectLayoutStyleError(
          deck({ width: 320, height: 180 }).append(
            slide({ id: "s1" }).append(
              box({ id: "parent", style: parentStyle }).append(
                box({ id: "child", style: childStyle }),
              ),
            ),
          ),
          { pathIncludes: "box[child]", field: `style.${key}` },
        );
      }
    }
  });

  it("rejects grid item properties outside grid parents", async () => {
    for (const parentStyle of [
      {},
      { display: "block" },
      { display: "flex", flexDirection: "row" },
    ] as const) {
      for (const [key, value] of [
        ["gridColumn", 1],
        ["gridRow", 1],
        ["justifySelf", "center"],
      ] as const) {
        await expectLayoutStyleError(
          deck({ width: 320, height: 180 }).append(
            slide({ id: "s1" }).append(
              box({ id: "parent", style: parentStyle }).append(
                box({ id: "child", style: { [key]: value } }),
              ),
            ),
          ),
          { pathIncludes: "box[child]", field: `style.${key}` },
        );
      }
    }
  });

  it("rejects self alignment outside flex and grid parents", async () => {
    for (const parentStyle of [{}, { display: "block" }] as const) {
      await expectLayoutStyleError(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            box({ id: "parent", style: parentStyle }).append(
              box({ id: "child", style: { alignSelf: "center" } }),
            ),
          ),
        ),
        { pathIncludes: "box[child]", field: "style.alignSelf" },
      );
    }
  });

  it("rejects item properties on the slide root", async () => {
    for (const [key, value] of [
      ["flexGrow", 1],
      ["flex", 1],
      ["gridColumn", 1],
      ["justifySelf", "center"],
      ["alignSelf", "center"],
    ] as const) {
      await expectLayoutStyleError(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1", style: { [key]: value } }),
        ),
        { pathIncludes: "slide[s1]", field: `style.${key}` },
      );
    }
  });

  it("resolves valid container and item properties in their matching modes", async () => {
    const document = deck({ width: 640, height: 360 }).append(
      slide({
        id: "s1",
        style: {
          display: "flex",
          flexDirection: "row",
          flexWrap: "wrap",
          justifyContent: "space-between",
          alignItems: "flex-start",
          alignContent: "center",
          gap: 8,
          rowGap: 4,
          columnGap: 2,
        },
      }).append(
        box({
          id: "flex-child",
          style: {
            flex: 1,
            flexGrow: 1,
            flexShrink: 1,
            flexBasis: 0,
            alignSelf: "center",
            height: 40,
          },
        }),
        box({
          id: "grid-container",
          style: {
            display: "grid",
            gridTemplateColumns: "1fr 1fr",
            gridTemplateRows: "auto",
            gridAutoRows: "auto",
            justifyItems: "center",
            alignItems: "center",
            alignContent: "stretch",
            gap: 4,
            rowGap: 2,
            columnGap: 2,
            alignSelf: "stretch",
            width: 200,
            height: 80,
          },
        }).append(
          box({
            id: "grid-child",
            style: {
              gridColumn: "1 / span 2",
              gridRow: 1,
              justifySelf: "end",
              alignSelf: "start",
            },
          }),
        ),
      ),
    );
    const resolution = await resolve(document);
    assert.equal(resolution.report.slides.length, 1);
  });
});
