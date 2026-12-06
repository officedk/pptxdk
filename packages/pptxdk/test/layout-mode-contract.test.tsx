import assert from "node:assert/strict";

import { BuildError, defineSlideLayout, resolve } from "@officedk/pptxdk";
import type { CommonNode } from "@officedk/pptxdk";
import {
  box,
  deck,
  placeholder,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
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

  it("rejects flex item properties on hidden children", async () => {
    for (const key of [
      "flex",
      "flexGrow",
      "flexShrink",
      "flexBasis",
    ] as const) {
      const childStyle = {
        display: "none",
        [key]: key === "flexBasis" ? "auto" : 1,
      } as never;
      await expectLayoutStyleError(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            box({ id: "parent", style: { display: "block" } }).append(
              box({ id: "hidden-child", style: childStyle }),
            ),
          ),
        ),
        { pathIncludes: "box[hidden-child]", field: `style.${key}` },
      );
    }
  });

  it("rejects flex item properties on bound native placeholders", async () => {
    const layout = defineSlideLayout({
      id: "placeholder-layout",
      name: "Placeholder Layout",
      type: "obj",
      placeholders: {
        content: {
          type: "obj",
          idx: 1,
          style: {
            position: "absolute",
            left: 32,
            top: 32,
            width: 200,
            height: 100,
          },
        },
      },
    });
    for (const parentStyle of [
      {},
      { display: "flex", flexDirection: "row" },
      { display: "grid", gridTemplateColumns: "1fr" },
    ] as const) {
      for (const [key, value] of [
        ["flexGrow", 2],
        ["flexShrink", 0],
        ["flexBasis", "auto"],
        ["flex", 1],
        ["gridColumn", 1],
        ["gridRow", 1],
        ["justifySelf", "center"],
        ["alignSelf", "center"],
        ["marginTop", 20],
        ["minWidth", 100],
        ["aspectRatio", 1.5],
      ] as const) {
        await expectLayoutStyleError(
          deck({ width: 320, height: 180 }).append(
            slideMaster({ id: "master" }).append(slideLayout(layout)),
            slide({ id: "s1", layout, style: parentStyle }).append(
              placeholder({
                id: "bound-placeholder",
                placeholder: "content",
                style: { [key]: value },
              }),
            ),
          ),
          {
            pathIncludes: "placeholder[bound-placeholder]",
            field: `style.${key}`,
          },
        );
      }
    }
  });

  it("recursively rejects cross-mode container and item properties inside display: none subtrees", async () => {
    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({ id: "hidden-parent", style: { display: "none" } }).append(
            box({
              id: "child",
              style: { flexGrow: 1, gridTemplateColumns: "1fr" },
            }),
          ),
        ),
      ),
      { pathIncludes: "box[child]", field: "style.gridTemplateColumns" },
    );

    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({ id: "hidden-parent", style: { display: "none" } }).append(
            box({ id: "child", style: { flexGrow: 1 } }),
          ),
        ),
      ),
      { pathIncludes: "box[child]", field: "style.flexGrow" },
    );

    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({ id: "hidden-parent", style: { display: "none" } }).append(
            box({ id: "nested-flex", style: { display: "flex" } }).append(
              box({ id: "grandchild", style: { gridColumn: 1 } }),
            ),
          ),
        ),
      ),
      { pathIncludes: "box[grandchild]", field: "style.gridColumn" },
    );

    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1", style: { display: "none" } }).append(
          box({ id: "slide-hidden-child", style: { justifySelf: "center" } }),
        ),
      ),
      { pathIncludes: "box[slide-hidden-child]", field: "style.justifySelf" },
    );
  });

  it("rejects flex item properties on absolutely positioned flex children", async () => {
    for (const [key, value] of [
      ["flex", 1],
      ["flexGrow", 1],
      ["flexShrink", 0],
      ["flexBasis", "auto"],
      ["alignSelf", "center"],
    ] as const) {
      await expectLayoutStyleError(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            box({
              id: "flex-parent",
              style: { display: "flex", flexDirection: "row" },
            }).append(
              box({
                id: "absolute-child",
                style: {
                  position: "absolute",
                  left: 0,
                  top: 0,
                  width: 40,
                  height: 20,
                  [key]: value,
                },
              }),
            ),
          ),
        ),
        { pathIncludes: "box[absolute-child]", field: `style.${key}` },
      );
    }
  });

  it("rejects Flex/Grid properties on master and layout placeholder slots", async () => {
    const layout = defineSlideLayout({
      id: "static-slot-layout",
      name: "Static Slot Layout",
      type: "obj",
      placeholders: {
        content: {
          type: "obj",
          style: {
            position: "absolute",
            left: 32,
            top: 32,
            width: 200,
            height: 100,
            gridTemplateColumns: "1fr",
          },
        },
      },
    });
    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slideMaster({
          id: "master",
          placeholders: {
            title: {
              type: "title",
              style: { flexDirection: "row" },
            },
          },
        }).append(slideLayout(layout)),
        slide({ id: "s1", layout }),
      ),
      {
        pathIncludes: "slide-master[master]",
        field: "placeholders.title.style.flexDirection",
      },
    );

    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slideMaster({ id: "master" }).append(slideLayout(layout)),
        slide({ id: "s1", layout }),
      ),
      {
        pathIncludes: "slide-layout[static-slot-layout]",
        field: "placeholders.content.style.gridTemplateColumns",
      },
    );
  });

  it("rejects Flex/Grid properties on footer placeholder overrides", async () => {
    const layout = defineSlideLayout({
      id: "footer-slot-layout",
      name: "Footer Slot Layout",
      type: "obj",
      preserve: true,
      footerPlaceholders: {
        footer: {
          style: { justifyContent: "center", position: "absolute" },
        },
      },
    });
    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slideMaster({ id: "master" }).append(slideLayout(layout)),
        slide({ id: "s1", layout }),
      ),
      {
        pathIncludes: "slide-layout[footer-slot-layout]",
        field: "footerPlaceholders.footer.style.justifyContent",
      },
    );

    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slideMaster({
          id: "master",
          footerPlaceholders: {
            dateTime: {
              style: { alignSelf: "center", position: "absolute" },
            },
          },
        }).append(slideLayout(layout)),
        slide({ id: "s1", layout }),
      ),
      {
        pathIncludes: "slide-master[master]",
        field: "footerPlaceholders.dateTime.style.alignSelf",
      },
    );

    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1", footer: { style: { flexDirection: "row" } } }),
      ),
      { pathIncludes: "slide[s1]", field: "footer.style.flexDirection" },
    );

    await expectLayoutStyleError(
      deck({ width: 320, height: 180 }).append(
        slide({
          id: "s1",
          footer: {
            text: "Confidential",
            style: { display: "none", marginTop: 40 },
          },
        }),
      ),
      { pathIncludes: "slide[s1]", field: "footer.style.display" },
    );

    for (const [key, value] of [
      ["display", "none"],
      ["display", "block"],
      ["position", "static"],
      ["position", "relative"],
      ["margin", 8],
      ["marginTop", 40],
      ["marginRight", 12],
      ["marginBottom", 12],
      ["marginLeft", 12],
      ["minWidth", 80],
      ["maxWidth", 240],
      ["minHeight", 20],
      ["maxHeight", 60],
      ["aspectRatio", 2],
      ["zIndex", 3],
    ] as const) {
      await expectLayoutStyleError(
        deck({ width: 320, height: 180 }).append(
          slide({
            id: "s1",
            footer: {
              text: "Confidential",
              style: {
                ...(key === "position" ? { left: 20, top: 20 } : {}),
                [key]: value,
              },
            },
          }),
        ),
        { pathIncludes: "slide[s1]", field: `footer.style.${key}` },
      );

      const badSlotLayout = defineSlideLayout({
        id: `bad-slot-${key}`,
        name: "Bad Slot Layout",
        type: "obj",
        placeholders: {
          content: {
            type: "obj",
            style: {
              ...(key === "position" ? { left: 20, top: 20 } : {}),
              [key]: value,
            },
          },
        },
      });
      await expectLayoutStyleError(
        deck({ width: 320, height: 180 }).append(
          slideMaster({ id: "master" }).append(slideLayout(badSlotLayout)),
          slide({ id: "s1", layout: badSlotLayout }),
        ),
        {
          pathIncludes: `slide-layout[bad-slot-${key}]`,
          field: `placeholders.content.style.${key}`,
        },
      );
    }

    const validSlotLayout = defineSlideLayout({
      id: "valid-slot-layout",
      name: "Valid Slot Layout",
      type: "obj",
      placeholders: {
        content: {
          type: "obj",
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 200,
            height: 96,
            padding: 8,
            background: "#EFF6FF",
          },
        },
      },
      footerPlaceholders: {
        footer: {
          text: "Valid Footer",
          style: {
            position: "absolute",
            left: 24,
            bottom: 12,
            width: 180,
            height: 24,
            paddingLeft: 4,
            fontSize: 10,
          },
        },
      },
    });
    const validSlotDoc = deck({ width: 320, height: 180 }).append(
      slideMaster({ id: "master" }).append(slideLayout(validSlotLayout)),
      slide({
        id: "s1",
        layout: validSlotLayout,
        footer: {
          text: "Slide Footer",
          style: { left: 24, top: 140, width: 180, height: 24, paddingTop: 2 },
        },
      }),
    );
    const resolvedSlots = await resolve(validSlotDoc);
    assert.equal(resolvedSlots.report.slides.length, 1);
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
