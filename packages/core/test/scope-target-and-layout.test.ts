import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { createResolver } from "#/document/stages.ts";
import { BuildError } from "#/kernel/build.ts";
import {
  CapabilityError,
  parseCapabilityLayoutContract,
  type ObjectCapabilityModule,
  type ScopeTargetObject,
} from "#/kernel/capability.ts";
import {
  CommonContainer,
  CommonNode,
  createDeckNode,
  createSlideNode,
} from "#/kernel/document.ts";

const boxOnlyModule: ObjectCapabilityModule = {
  declaration: "test-box",
  bind(input, context) {
    const contract = parseCapabilityLayoutContract({
      nativeKind: "sp",
      props: input.props,
      allowedStyleKeys: new Set([
        "display",
        "position",
        "left",
        "top",
        "width",
        "height",
        "flexDirection",
        "gap",
      ]),
      allowPadding: false,
      isContainer: true,
      path: context.path,
    });
    const emitsObject = input.props["emits"] === true;
    return {
      contract,
      container: {
        children: input.children,
        emitsObject,
        childComposition: "siblings",
      },
      resolve(ctx) {
        const box = ctx.layoutBox ?? { x: 0, y: 0, width: 100, height: 100 };
        return {
          observation: {
            id: ctx.id,
            kind: "shape",
            name:
              typeof input.props["id"] === "string"
                ? input.props["id"]
                : String(ctx.id),
            box,
          },
          extensions: [],
          emit: () => ({ xml: "" }),
        };
      },
    };
  },
};

const groupOnlyModule: ObjectCapabilityModule = {
  declaration: "test-group",
  bind(input, context) {
    const contract = parseCapabilityLayoutContract({
      nativeKind: "grpSp",
      props: input.props,
      allowedStyleKeys: new Set([
        "display",
        "position",
        "left",
        "top",
        "width",
        "height",
      ]),
      allowPadding: false,
      isContainer: true,
      path: context.path,
    });
    return {
      contract,
      container: {
        children: input.children,
        emitsObject: true,
        childComposition: "members",
        restrictsMemberContinuity: true,
        observesLayout: false,
        propagatesBaseline: false,
      },
      resolve(ctx) {
        const members = ctx.resolveChildren(input.children);
        return {
          observation: {
            id: ctx.id,
            kind: "group",
            name:
              typeof input.props["id"] === "string"
                ? input.props["id"]
                : String(ctx.id),
            box: { x: 0, y: 0, width: 200, height: 200 },
            members: members.objects,
          },
          extensions: [],
          emit: () => ({ xml: "" }),
        };
      },
    };
  },
};

const targetShapeModule: ObjectCapabilityModule = {
  declaration: "test-shape",
  bind(input, context) {
    const contract = parseCapabilityLayoutContract({
      nativeKind: "sp",
      props: input.props,
      allowedStyleKeys: new Set([
        "display",
        "position",
        "left",
        "top",
        "width",
        "height",
        "rotate",
        "flipH",
        "flipV",
      ]),
      allowPadding: false,
      path: context.path,
    });
    return {
      contract,
      resolve(ctx) {
        const box = ctx.layoutBox ?? { x: 0, y: 0, width: 80, height: 40 };
        return {
          observation: {
            id: ctx.id,
            kind: "shape",
            name:
              typeof input.props["id"] === "string"
                ? input.props["id"]
                : String(ctx.id),
            box,
          },
          transform: {
            box,
            angle: Number(
              (input.props["style"] as Record<string, unknown> | undefined)?.[
                "rotate"
              ] ?? 0,
            ),
            flipH: Boolean(
              (input.props["style"] as Record<string, unknown> | undefined)?.[
                "flipH"
              ],
            ),
            flipV: Boolean(
              (input.props["style"] as Record<string, unknown> | undefined)?.[
                "flipV"
              ],
            ),
          },
          extensions: [],
          emit: () => ({ xml: "" }),
        };
      },
    };
  },
};

const connectorProbeModule: ObjectCapabilityModule = {
  declaration: "test-connector",
  bind(input, context) {
    const hasEndpoints =
      input.props["fromId"] !== undefined || input.props["toId"] !== undefined;
    const contract = parseCapabilityLayoutContract({
      nativeKind: "cxnSp",
      props: input.props,
      allowedStyleKeys: new Set([
        "display",
        "position",
        "left",
        "top",
        "width",
        "height",
      ]),
      allowPadding: false,
      excludedFromLayout: hasEndpoints,
      path: context.path,
    });
    return {
      contract,
      resolve(ctx) {
        if (!hasEndpoints) {
          return {
            observation: {
              id: ctx.id,
              kind: "line",
              name:
                typeof input.props["id"] === "string"
                  ? input.props["id"]
                  : String(ctx.id),
              box: ctx.layoutBox ?? { x: 0, y: 0, width: 10, height: 0 },
            },
            extensions: [],
            emit: () => ({ xml: "" }),
          };
        }
        const fromId = String(input.props["fromId"]);
        const toId = String(input.props["toId"]);
        const fromTarget: ScopeTargetObject | undefined =
          ctx.resolveTargetObject?.(fromId);
        const toTarget: ScopeTargetObject | undefined =
          ctx.resolveTargetObject?.(toId);
        if (fromTarget === undefined || toTarget === undefined) {
          throw new CapabilityError(
            "broken-reference",
            `Missing target ${fromTarget === undefined ? fromId : toId}`,
          );
        }
        const x1 = fromTarget.box.x + fromTarget.box.width;
        const y1 = fromTarget.box.y + fromTarget.box.height / 2;
        const x2 = toTarget.box.x;
        const y2 = toTarget.box.y + toTarget.box.height / 2;
        return {
          observation: {
            id: ctx.id,
            kind: "line",
            name: `${fromTarget.spid}->${toTarget.spid}`,
            box: {
              x: Math.min(x1, x2),
              y: Math.min(y1, y2),
              width: Math.abs(x2 - x1),
              height: Math.abs(y2 - y1),
            },
          },
          extensions: [],
          emit: () => ({ xml: "" }),
        };
      },
    };
  },
};

const resolveTest = createResolver([
  boxOnlyModule,
  groupOnlyModule,
  targetShapeModule,
  connectorProbeModule,
]);

describe("Core scope target lookup and excludedFromLayout contract", () => {
  it("excludes endpoint-mode nodes from flex layout while resolving both backward and forward targets", async () => {
    const doc = createDeckNode({ width: 960, height: 540 }).append(
      createSlideNode({ id: "s1" }).append(
        new CommonContainer("test-box", "test-box", {
          style: {
            display: "flex",
            flexDirection: "row",
            gap: 20,
            width: 400,
            height: 100,
          },
        }).append(
          new CommonNode("test-shape", "test-shape", {
            id: "a",
            style: { width: 80, height: 40 },
          }),
          // Forward reference inside flex row should NOT add a 20px gap!
          new CommonNode("test-connector", "test-connector", {
            id: "conn",
            fromId: "a",
            toId: "b",
          }),
          new CommonNode("test-shape", "test-shape", {
            id: "b",
            style: { width: 80, height: 40 },
          }),
        ),
      ),
    );

    const resolution = await resolveTest(doc);
    const s1 = resolution.slide("s1");
    assert.deepEqual(s1.get("a").box, { x: 0, y: 0, width: 80, height: 40 });
    // Without excludedFromLayout, b.x would be 80 + 20 + 0 + 20 = 120. With excludedFromLayout, b.x is 100!
    assert.deepEqual(s1.get("b").box, { x: 100, y: 0, width: 80, height: 40 });
    assert.deepEqual(s1.get("conn").box, {
      x: 80,
      y: 20,
      width: 20,
      height: 0,
    });
    assert.equal(
      s1.get("conn").objects[0]?.name,
      `${s1.get("a").objects[0]!.id}->${s1.get("b").objects[0]!.id}`,
    );
  });

  it("resolves targets across anonymous containers and inside groups, while rejecting hidden, non-native, and cross-scope targets", async () => {
    const validGroupDoc = createDeckNode({ width: 960, height: 540 }).append(
      createSlideNode({ id: "s1" }).append(
        new CommonContainer("test-box", "test-box", {
          style: { width: 300, height: 200 },
        }).append(
          new CommonNode("test-shape", "test-shape", {
            id: "inside-anon",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 50,
              height: 30,
            },
          }),
        ),
        new CommonNode("test-connector", "test-connector", {
          id: "c-anon",
          fromId: "inside-anon",
          toId: "outer",
        }),
        new CommonNode("test-shape", "test-shape", {
          id: "outer",
          style: {
            position: "absolute",
            left: 200,
            top: 10,
            width: 50,
            height: 30,
          },
        }),
        new CommonContainer("test-group", "test-group", { id: "g1" }).append(
          new CommonNode("test-connector", "test-connector", {
            id: "g-conn",
            fromId: "g-a",
            toId: "g-b",
          }),
          new CommonNode("test-shape", "test-shape", {
            id: "g-a",
            style: {
              position: "absolute",
              left: 20,
              top: 100,
              width: 40,
              height: 20,
            },
          }),
          new CommonNode("test-shape", "test-shape", {
            id: "g-b",
            style: {
              position: "absolute",
              left: 120,
              top: 100,
              width: 40,
              height: 20,
            },
          }),
        ),
      ),
    );
    const res = await resolveTest(validGroupDoc);
    assert.deepEqual(res.slide("s1").get("c-anon").box, {
      x: 60,
      y: 25,
      width: 140,
      height: 0,
    });
    assert.deepEqual(res.slide("s1").get("g1").get("g-conn").box, {
      x: 60,
      y: 110,
      width: 60,
      height: 0,
    });

    const assertBrokenReference = (fn: () => Promise<unknown>) =>
      assert.rejects(
        fn,
        (error) =>
          error instanceof BuildError &&
          error.diagnostics.some((entry) => entry.code === "broken-reference"),
      );

    // Hidden target -> broken-reference
    await assertBrokenReference(() =>
      resolveTest(
        createDeckNode({ width: 960, height: 540 }).append(
          createSlideNode({ id: "s1" }).append(
            new CommonNode("test-shape", "test-shape", {
              id: "a",
              style: { display: "none", width: 40, height: 20 },
            }),
            new CommonNode("test-shape", "test-shape", {
              id: "b",
              style: {
                position: "absolute",
                left: 100,
                top: 0,
                width: 40,
                height: 20,
              },
            }),
            new CommonNode("test-connector", "test-connector", {
              fromId: "a",
              toId: "b",
            }),
          ),
        ),
      ),
    );

    // Pure logical Box (emitsObject: false) -> broken-reference
    await assertBrokenReference(() =>
      resolveTest(
        createDeckNode({ width: 960, height: 540 }).append(
          createSlideNode({ id: "s1" }).append(
            new CommonContainer("test-box", "test-box", {
              id: "logical-box",
              emits: false,
            }),
            new CommonNode("test-shape", "test-shape", {
              id: "b",
              style: {
                position: "absolute",
                left: 100,
                top: 0,
                width: 40,
                height: 20,
              },
            }),
            new CommonNode("test-connector", "test-connector", {
              fromId: "logical-box",
              toId: "b",
            }),
          ),
        ),
      ),
    );

    // Cross-scope target inside named Box -> broken-reference
    await assertBrokenReference(() =>
      resolveTest(
        createDeckNode({ width: 960, height: 540 }).append(
          createSlideNode({ id: "s1" }).append(
            new CommonContainer("test-box", "test-box", {
              id: "named-box",
            }).append(
              new CommonNode("test-shape", "test-shape", {
                id: "scoped",
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 40,
                  height: 20,
                },
              }),
            ),
            new CommonNode("test-shape", "test-shape", {
              id: "b",
              style: {
                position: "absolute",
                left: 100,
                top: 0,
                width: 40,
                height: 20,
              },
            }),
            new CommonNode("test-connector", "test-connector", {
              fromId: "scoped",
              toId: "b",
            }),
          ),
        ),
      ),
    );
  });
});

const layoutStyleKeys = new Set([
  "display",
  "position",
  "left",
  "top",
  "right",
  "bottom",
  "inset",
  "width",
  "height",
  "minWidth",
  "maxWidth",
  "minHeight",
  "maxHeight",
  "padding",
  "paddingTop",
  "paddingRight",
  "paddingBottom",
  "paddingLeft",
  "margin",
  "flexDirection",
  "flex",
  "flexGrow",
  "flexShrink",
  "flexBasis",
  "alignItems",
  "alignSelf",
  "alignContent",
  "justifyItems",
  "justifySelf",
  "gap",
  "rowGap",
  "columnGap",
  "gridTemplateColumns",
  "gridTemplateRows",
  "gridAutoRows",
  "gridColumn",
  "gridRow",
]);

const layoutBoxModule: ObjectCapabilityModule = {
  declaration: "layout-box",
  bind(input, context) {
    const contract = parseCapabilityLayoutContract({
      nativeKind: "sp",
      props: input.props,
      allowedStyleKeys: layoutStyleKeys,
      allowPadding: true,
      isContainer: true,
      path: context.path,
    });
    return {
      contract,
      container: {
        children: input.children,
        emitsObject: input.props["emits"] !== false,
        childComposition: "siblings",
      },
      resolve(ctx) {
        return {
          observation: {
            id: ctx.id,
            kind: "shape",
            name:
              typeof input.props["id"] === "string"
                ? input.props["id"]
                : String(ctx.id),
            box: ctx.layoutBox ?? { x: 0, y: 0, width: 0, height: 0 },
          },
          extensions: [],
          emit: () => ({ xml: "" }),
        };
      },
    };
  },
};

const measuredLeafModule: ObjectCapabilityModule = {
  declaration: "measured-leaf",
  bind(input, context) {
    const contract = {
      ...parseCapabilityLayoutContract({
        nativeKind: "sp",
        props: input.props,
        allowedStyleKeys: new Set([
          "display",
          "position",
          "width",
          "height",
          "margin",
          "alignSelf",
          "justifySelf",
          "gridColumn",
          "gridRow",
        ]),
        allowPadding: false,
        path: context.path,
      }),
      contentMinimumsEnforced: true,
    };
    return {
      contract,
      measureLayout(ctx) {
        const naturalWidth = Number(input.props["naturalWidth"] ?? 80);
        const naturalHeight = Number(input.props["naturalHeight"] ?? 40);
        const w =
          ctx.widthMode === "exactly" && ctx.availableWidth !== undefined
            ? ctx.availableWidth
            : naturalWidth;
        const h =
          ctx.heightMode === "exactly" && ctx.availableHeight !== undefined
            ? ctx.availableHeight
            : naturalHeight;
        return { width: w, height: h };
      },
      resolve(ctx) {
        return {
          observation: {
            id: ctx.id,
            kind: "shape",
            name:
              typeof input.props["id"] === "string"
                ? input.props["id"]
                : String(ctx.id),
            box: ctx.layoutBox ?? { x: 0, y: 0, width: 0, height: 0 },
          },
          extensions: [],
          emit: () => ({ xml: "" }),
        };
      },
    };
  },
};

const resolveGridTest = createResolver([layoutBoxModule, measuredLeafModule]);

function gridBox(
  id: string | undefined,
  style: Record<string, unknown>,
  children: CommonNode[] = [],
): CommonContainer {
  const node = new CommonContainer("layout-box", "layout-box", {
    ...(id === undefined ? {} : { id }),
    style,
  });
  if (children.length > 0) node.append(...children);
  return node;
}

function measuredLeaf(
  id: string,
  style: Record<string, unknown>,
  naturalWidth = 80,
  naturalHeight = 40,
): CommonNode {
  return new CommonNode("measured-leaf", "measured-leaf", {
    id,
    naturalWidth,
    naturalHeight,
    style,
  });
}

function gridRowHeights(
  resolution: Awaited<ReturnType<typeof resolveGridTest>>,
  slideId: string,
  authorId: string,
): readonly number[] | undefined {
  const slideReport = resolution.report.slides.find(
    (entry) => entry.authorId === slideId,
  );
  return slideReport?.layouts?.find((entry) => entry.authorId === authorId)
    ?.rowHeights;
}

describe("Core Grid definite-height auto row stretch and alignContent", () => {
  it("accepts alignContent on display: grid while rejecting it on block containers and leaf nodes", async () => {
    const valid = await resolveGridTest(
      createDeckNode({ width: 400, height: 300 }).append(
        createSlideNode({ id: "s1" }).append(
          gridBox(
            "g",
            {
              display: "grid",
              width: 200,
              height: 150,
              gridTemplateColumns: "1fr",
              gridTemplateRows: "40px",
              alignContent: "center",
            },
            [gridBox("item", { height: 40 })],
          ),
        ),
      ),
    );
    assert.ok(valid.slide("s1").get("g").get("item").box !== undefined);

    await assert.rejects(
      async () =>
        resolveGridTest(
          createDeckNode({ width: 400, height: 300 }).append(
            createSlideNode({ id: "s1" }).append(
              gridBox("block-bad", {
                width: 200,
                height: 150,
                alignContent: "center",
              }),
            ),
          ),
        ),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (entry) =>
            entry.code === "invalid-style" &&
            entry.field === "style.alignContent" &&
            entry.path.includes("block-bad"),
        ),
    );

    await assert.rejects(
      async () =>
        resolveGridTest(
          createDeckNode({ width: 400, height: 300 }).append(
            createSlideNode({ id: "s1" }).append(
              new CommonNode("measured-leaf", "measured-leaf", {
                id: "leaf-bad",
                style: { width: 100, height: 40, alignContent: "center" },
              }),
            ),
          ),
        ),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (entry) =>
            entry.code === "unknown-prop" && entry.path.includes("leaf-bad"),
        ),
    );
  });

  it("stretches auto rows in definite-height grid containers (explicit height, flex: 1, cross-stretch, absolute inset, percent) when no fr row exists", async () => {
    const res = await resolveGridTest(
      createDeckNode({ width: 900, height: 600 }).append(
        createSlideNode({
          id: "definite-sources",
          style: {
            display: "flex",
            flexDirection: "column",
            padding: 20,
            gap: 10,
          },
        }).append(
          // 1. Explicit height with omitted gridTemplateRows (3 columns, 1 implicit auto row)
          gridBox(
            "explicit-grid",
            {
              display: "grid",
              height: 140,
              padding: 10,
              gridTemplateColumns: "1fr 1fr 1fr",
              columnGap: 10,
            },
            [
              measuredLeaf("c1", {}, 80, 30),
              measuredLeaf("c2", {}, 80, 50),
              gridBox("c3", { display: "flex", flexDirection: "column" }, [
                measuredLeaf("c3-inner", {}, 60, 20),
              ]),
            ],
          ),
          // 2. Horizontal flex cross-axis stretch (sibling height: 120)
          gridBox("hflex", { display: "flex", flexDirection: "row", gap: 10 }, [
            gridBox("h-sibling", { width: 100, height: 120 }),
            gridBox(
              "cross-stretched-grid",
              {
                display: "grid",
                flex: 1,
                padding: 10,
                gridTemplateColumns: "1fr",
              },
              [measuredLeaf("cross-item", {}, 80, 30)],
            ),
          ]),
          // 3. flex: 1 in column flex Slide (remaining height: 560 - 140 - 120 - 20 = 280)
          gridBox(
            "flex-grow-grid",
            {
              display: "grid",
              flex: 1,
              padding: 10,
              gridTemplateColumns: "1fr",
              rowGap: 10,
            },
            [
              // Row 0: FlexBox (natural 50) vs Row 1: measuredLeaf (natural 30) — checks 3-pass stability!
              gridBox(
                "row0-flex",
                { display: "flex", flexDirection: "column" },
                [measuredLeaf("row0-child", {}, 80, 50)],
              ),
              measuredLeaf("row1-leaf", {}, 80, 30),
            ],
          ),
        ),
        // Absolute top/bottom inset definite-height grid & percent height grid
        createSlideNode({ id: "inset-and-percent" }).append(
          gridBox(
            "inset-grid",
            {
              display: "grid",
              position: "absolute",
              left: 20,
              width: 300,
              top: 30,
              bottom: 50,
              gridTemplateColumns: "1fr",
              gridTemplateRows: "60px auto",
              rowGap: 10,
            },
            [
              measuredLeaf("fixed-row-item", {}, 80, 30),
              measuredLeaf("auto-row-item", {}, 80, 40),
            ],
          ),
          gridBox(
            "percent-grid",
            {
              display: "grid",
              position: "absolute",
              left: 340,
              top: 0,
              width: 200,
              height: "50%",
              padding: 10,
              gridTemplateColumns: "1fr",
            },
            [measuredLeaf("pct-item", {}, 80, 40)],
          ),
        ),
      ),
    );

    const s1 = res.slide("definite-sources");
    const explicit = s1.get("explicit-grid");
    assert.deepEqual(
      gridRowHeights(res, "definite-sources", "explicit-grid"),
      [120],
    );
    assert.equal(explicit.get("c1").box?.height, 120);
    assert.equal(explicit.get("c2").box?.height, 120);
    assert.equal(explicit.get("c3").box?.height, 120);

    const crossGrid = s1.get("hflex").get("cross-stretched-grid");
    assert.deepEqual(
      gridRowHeights(res, "definite-sources", "cross-stretched-grid"),
      [100],
    );
    assert.equal(crossGrid.get("cross-item").box?.height, 100);

    const flexGrid = s1.get("flex-grow-grid");
    // outer height = 280, padding = 20 -> innerHeight = 260.
    // row0 natural = 50, row1 natural = 30, rowGap = 10 -> freeHeight = 260 - 80 - 10 = 170 -> +85 each.
    assert.deepEqual(
      gridRowHeights(res, "definite-sources", "flex-grow-grid"),
      [135, 115],
    );
    assert.equal(flexGrid.get("row0-flex").box?.height, 135);
    assert.equal(flexGrid.get("row1-leaf").box?.height, 115);

    const s2 = res.slide("inset-and-percent");
    const insetGrid = s2.get("inset-grid");
    // Slide height 600, top 30, bottom 50 -> height 520. Row 0 fixed 60, gap 10 -> row 1 = 450.
    assert.deepEqual(
      gridRowHeights(res, "inset-and-percent", "inset-grid"),
      [60, 450],
    );
    assert.equal(insetGrid.get("fixed-row-item").box?.height, 60);
    assert.equal(insetGrid.get("auto-row-item").box?.height, 450);

    // 50% of 600 = 300, minus 20 padding = 280.
    assert.deepEqual(
      gridRowHeights(res, "inset-and-percent", "percent-grid"),
      [280],
    );
    assert.equal(s2.get("percent-grid").get("pct-item").box?.height, 280);
  });

  it("preserves auto+1fr tracks, content-sized grids (even with padding), nested start-aligned grids, and overflowing rows", async () => {
    const res = await resolveGridTest(
      createDeckNode({ width: 600, height: 800 }).append(
        createSlideNode({
          id: "boundaries",
          style: {
            display: "flex",
            flexDirection: "column",
            alignItems: "flex-start",
            gap: 10,
          },
        }).append(
          // 1. gridTemplateRows: "auto 1fr" -> auto row stays compact, 1fr row takes remainder
          gridBox(
            "auto-fr-grid",
            {
              display: "grid",
              width: 300,
              height: 200,
              gridTemplateColumns: "1fr",
              gridTemplateRows: "auto 1fr",
              rowGap: 10,
            },
            [
              measuredLeaf("header", {}, 100, 32),
              measuredLeaf("body", {}, 100, 20),
            ],
          ),
          // 2. Content-sized grid WITH padding (must NOT mistake padding for definite height across 3 passes!)
          gridBox(
            "padded-content-grid",
            {
              display: "grid",
              width: 300,
              padding: 15,
              gridTemplateColumns: "1fr",
              rowGap: 8,
            },
            [
              measuredLeaf("p-item-1", {}, 100, 25),
              measuredLeaf("p-item-2", {}, 100, 35),
            ],
          ),
          // 3. Outer grid with alignItems: "start" hosting a nested content-sized grid vs default "stretch"
          gridBox(
            "nested-host",
            {
              display: "grid",
              width: 400,
              height: 150,
              gridTemplateColumns: "1fr 1fr",
              columnGap: 10,
              alignItems: "start",
            },
            [
              gridBox(
                "nested-start-grid",
                { display: "grid", gridTemplateColumns: "1fr", padding: 5 },
                [measuredLeaf("ns-leaf", {}, 80, 30)],
              ),
              gridBox(
                "nested-stretch-grid",
                {
                  display: "grid",
                  gridTemplateColumns: "1fr",
                  alignSelf: "stretch",
                  padding: 5,
                },
                [measuredLeaf("nst-leaf", {}, 80, 30)],
              ),
            ],
          ),
          // 4. Content overflow in definite-height grid (freeHeight <= 0) -> no shrinking
          gridBox(
            "overflow-grid",
            {
              display: "grid",
              width: 200,
              height: 60,
              gridTemplateColumns: "1fr",
              rowGap: 10,
            },
            [
              measuredLeaf("ov-1", {}, 80, 45),
              measuredLeaf("ov-2", {}, 80, 45),
            ],
          ),
        ),
      ),
    );

    const s1 = res.slide("boundaries");
    const autoFr = s1.get("auto-fr-grid");
    assert.deepEqual(
      gridRowHeights(res, "boundaries", "auto-fr-grid"),
      [32, 158],
    );
    assert.equal(autoFr.get("header").box?.height, 32);
    assert.equal(autoFr.get("body").box?.height, 158);

    const paddedContent = s1.get("padded-content-grid");
    // 15 + 25 + 8 + 35 + 15 = 98
    assert.deepEqual(
      gridRowHeights(res, "boundaries", "padded-content-grid"),
      [25, 35],
    );
    assert.equal(paddedContent.box?.height, 98);

    const nestedHost = s1.get("nested-host");
    const nestedStart = nestedHost.get("nested-start-grid");
    assert.equal(nestedStart.box?.height, 40);
    assert.deepEqual(
      gridRowHeights(res, "boundaries", "nested-start-grid"),
      [30],
    );

    const nestedStretch = nestedHost.get("nested-stretch-grid");
    assert.equal(nestedStretch.box?.height, 150);
    assert.deepEqual(
      gridRowHeights(res, "boundaries", "nested-stretch-grid"),
      [140],
    );

    assert.deepEqual(
      gridRowHeights(res, "boundaries", "overflow-grid"),
      [45, 45],
    );
  });

  it("positions and distributes grid rows for all alignContent values in definite-height containers", async () => {
    const alignments = [
      "stretch",
      "start",
      "flex-start",
      "center",
      "end",
      "flex-end",
      "space-between",
      "space-around",
      "space-evenly",
    ] as const;

    const deckNode = createDeckNode({ width: 400, height: 300 });
    for (const alignContent of alignments) {
      deckNode.append(
        createSlideNode({ id: `slide-${alignContent}` }).append(
          gridBox(
            "grid",
            {
              display: "grid",
              width: 200,
              height: 220,
              padding: 10,
              rowGap: 10,
              gridTemplateColumns: "1fr",
              alignContent,
            },
            [
              measuredLeaf("r1", { height: 40 }, 80, 40),
              measuredLeaf("r2", { height: 40 }, 80, 40),
            ],
          ),
        ),
      );
    }
    // Single-row space-between fallback, multi-row span under space-between, overflow under center, and root grid slide
    deckNode.append(
      createSlideNode({ id: "edge-cases" }).append(
        gridBox(
          "single-row-sb",
          {
            display: "grid",
            width: 100,
            height: 220,
            padding: 10,
            gridTemplateColumns: "1fr",
            alignContent: "space-between",
          },
          [measuredLeaf("only", { height: 40 }, 80, 40)],
        ),
        gridBox(
          "span-sb",
          {
            display: "grid",
            position: "absolute",
            left: 110,
            top: 0,
            width: 120,
            height: 220,
            padding: 10,
            rowGap: 10,
            gridTemplateColumns: "1fr 1fr",
            alignContent: "space-between",
          },
          [
            measuredLeaf("c1-r1", { height: 40 }, 40, 40),
            measuredLeaf("c2-span", { gridRow: "1 / span 2" }, 40, 40),
            measuredLeaf("c1-r2", { height: 40 }, 40, 40),
          ],
        ),
        gridBox(
          "overflow-center",
          {
            display: "grid",
            position: "absolute",
            left: 240,
            top: 0,
            width: 120,
            height: 70,
            padding: 10,
            rowGap: 10,
            gridTemplateColumns: "1fr",
            alignContent: "center",
          },
          [
            measuredLeaf("ov1", { height: 40 }, 80, 40),
            measuredLeaf("ov2", { height: 40 }, 80, 40),
          ],
        ),
      ),
      createSlideNode({
        id: "root-grid-slide",
        style: {
          display: "grid",
          padding: 20,
          gridTemplateColumns: "1fr 1fr",
          columnGap: 20,
        },
      }).append(
        measuredLeaf("root-left", {}, 80, 40),
        measuredLeaf("root-right", {}, 80, 60),
      ),
    );

    const res = await resolveGridTest(deckNode);
    const rowYs = (alignContent: string) => {
      const g = res.slide(`slide-${alignContent}`).get("grid");
      return [g.get("r1").box?.y, g.get("r2").box?.y];
    };

    // remainingHeight = 200 - 40 - 40 - 10 = 110
    assert.deepEqual(gridRowHeights(res, "slide-stretch", "grid"), [95, 95]);
    assert.deepEqual(rowYs("stretch"), [10, 115]);
    assert.deepEqual(gridRowHeights(res, "slide-start", "grid"), [40, 40]);
    assert.deepEqual(rowYs("start"), [10, 60]);
    assert.deepEqual(rowYs("flex-start"), [10, 60]);
    assert.deepEqual(rowYs("center"), [65, 115]);
    assert.deepEqual(rowYs("end"), [120, 170]);
    assert.deepEqual(rowYs("flex-end"), [120, 170]);
    assert.deepEqual(rowYs("space-between"), [10, 170]);
    assert.deepEqual(rowYs("space-around"), [37.5, 142.5]);

    const evenlyYs = rowYs("space-evenly");
    const step = 110 / 3;
    assert.ok(Math.abs((evenlyYs[0] ?? 0) - (10 + step)) < 0.05);
    assert.ok(
      Math.abs((evenlyYs[1] ?? 0) - (10 + step + 40 + 10 + step)) < 0.05,
    );

    const edge = res.slide("edge-cases");
    assert.equal(edge.get("single-row-sb").get("only").box?.y, 10);
    assert.equal(edge.get("span-sb").get("c2-span").box?.y, 10);
    assert.equal(edge.get("span-sb").get("c2-span").box?.height, 200);
    assert.equal(edge.get("overflow-center").get("ov1").box?.y, 10);
    assert.equal(edge.get("overflow-center").get("ov2").box?.y, 60);

    const rootGrid = res.slide("root-grid-slide");
    assert.deepEqual(
      gridRowHeights(res, "root-grid-slide", "root-grid-slide"),
      undefined,
    );
    assert.equal(rootGrid.get("root-left").box?.height, 260);
    assert.equal(rootGrid.get("root-right").box?.height, 260);
  });

  it("cross-axis stretches flex-participating Grid containers next to taller Grid siblings without collapsing or overriding explicit-height row Flex", async () => {
    const res = await resolveGridTest(
      createDeckNode({ width: 700, height: 800 }).append(
        createSlideNode({
          id: "flex-grid-stretch",
          style: {
            display: "flex",
            flexDirection: "column",
            gap: 10,
          },
        }).append(
          // 1. Row Flex (auto height) with tall Grid sibling (240) and shorter natural-height Grid (60)
          gridBox("row-with-fixed-child", { display: "flex", width: 600 }, [
            gridBox("tall-sibling-1", { display: "grid", width: 200 }, [
              measuredLeaf("tall-leaf-1", { height: 240 }, 100, 240),
            ]),
            gridBox("stretched-grid-1", { display: "grid", flex: 1 }, [
              gridBox("cell-box-1", {}, [
                measuredLeaf("inner-leaf-1", { height: 60 }, 80, 60),
              ]),
            ]),
          ]),
          // 2. Row Flex (auto height) with tall Grid sibling (240) and stretched-leaf Grid (100% height)
          gridBox("row-with-stretched-leaf", { display: "flex", width: 600 }, [
            gridBox("tall-sibling-2", { display: "grid", width: 200 }, [
              measuredLeaf("tall-leaf-2", { height: 240 }, 100, 240),
            ]),
            gridBox("stretched-grid-2", { display: "grid", flex: 1 }, [
              measuredLeaf(
                "stretched-leaf-2",
                { width: "100%", height: "100%" },
                40,
                0,
              ),
            ]),
          ]),
          // 3. Content-sized row Flex where Grid child itself (60) is taller than sibling (30)
          gridBox("row-self-sized", { display: "flex", width: 600 }, [
            gridBox("short-sibling-3", { width: 200, height: 30 }),
            gridBox("self-tall-grid", { display: "grid", flex: 1 }, [
              measuredLeaf("self-tall-leaf", { height: 60 }, 80, 60),
            ]),
          ]),
          // 4. Explicit-height row Flex (height: 40) where child Grid natural height is 60
          gridBox(
            "row-explicit-height",
            { display: "flex", width: 600, height: 40 },
            [
              gridBox("explicit-parent-grid", { display: "grid", flex: 1 }, [
                measuredLeaf("explicit-parent-leaf", { height: 60 }, 80, 60),
              ]),
            ],
          ),
        ),
      ),
    );

    const s1 = res.slide("flex-grid-stretch");
    const row1 = s1.get("row-with-fixed-child");
    assert.equal(row1.get("stretched-grid-1").box?.height, 240);
    assert.equal(
      row1.get("stretched-grid-1").get("cell-box-1").box?.height,
      240,
    );

    const row2 = s1.get("row-with-stretched-leaf");
    assert.equal(row2.get("stretched-grid-2").box?.height, 240);
    assert.equal(
      row2.get("stretched-grid-2").get("stretched-leaf-2").box?.height,
      240,
    );

    const row3 = s1.get("row-self-sized");
    assert.equal(row3.box?.height, 60);
    assert.equal(row3.get("self-tall-grid").box?.height, 60);
    assert.equal(row3.get("short-sibling-3").box?.height, 30);

    const row4 = s1.get("row-explicit-height");
    assert.equal(row4.get("explicit-parent-grid").box?.height, 40);
  });

  it("propagates recursive definite height across column-flex, opposite-inset absolute, nested row-flex, and percent-inside-auto-absolute parents", async () => {
    const res = await resolveGridTest(
      createDeckNode({ width: 700, height: 200 }).append(
        createSlideNode({
          id: "recursive-definite-height",
        }).append(
          // 1. Column-flex (height: 200) -> flex: 1, minHeight: 0 row Flex (40px) -> Grid (natural 60px)
          gridBox(
            "col-flex-host",
            {
              display: "flex",
              flexDirection: "column",
              position: "absolute",
              left: 0,
              top: 0,
              width: 150,
              height: 200,
            },
            [
              gridBox("col-spacer", { height: 160 }),
              gridBox(
                "col-row-flex",
                { display: "flex", flex: 1, minHeight: 0 },
                [
                  gridBox("col-grid", { display: "grid", flex: 1 }, [
                    measuredLeaf("col-leaf", { height: 60 }, 80, 60),
                  ]),
                ],
              ),
            ],
          ),
          // 2. Absolute row Flex with opposite top/bottom (200 - 20 - 140 = 40px) -> Grid (natural 60px)
          gridBox(
            "abs-inset-row-flex",
            {
              display: "flex",
              position: "absolute",
              left: 160,
              top: 20,
              bottom: 140,
              width: 150,
            },
            [
              gridBox("abs-inset-grid", { display: "grid", flex: 1 }, [
                measuredLeaf("abs-inset-leaf", { height: 60 }, 80, 60),
              ]),
            ],
          ),
          // 3. Outer height: 40 row Flex cross-stretching inner row Flex -> Grid (natural 60px)
          gridBox(
            "outer-row-flex",
            {
              display: "flex",
              position: "absolute",
              left: 320,
              top: 0,
              width: 150,
              height: 40,
            },
            [
              gridBox("inner-row-flex", { display: "flex", flex: 1 }, [
                gridBox("nested-row-grid", { display: "grid", flex: 1 }, [
                  measuredLeaf("nested-row-leaf", { height: 60 }, 80, 60),
                ]),
              ]),
            ],
          ),
          // 4. Auto-height position: absolute Box -> height: "50%" row Flex -> Grid (natural 60px)
          gridBox(
            "auto-abs-box",
            {
              position: "absolute",
              left: 480,
              top: 0,
              width: 150,
            },
            [
              gridBox("pct-row-flex", { display: "flex", height: "50%" }, [
                gridBox("pct-auto-grid", { display: "grid", flex: 1 }, [
                  measuredLeaf("pct-auto-leaf", { height: 60 }, 80, 60),
                ]),
              ]),
            ],
          ),
        ),
      ),
    );

    const s1 = res.slide("recursive-definite-height");
    assert.equal(
      s1.get("col-flex-host").get("col-row-flex").get("col-grid").box?.height,
      40,
    );
    assert.equal(
      s1.get("abs-inset-row-flex").get("abs-inset-grid").box?.height,
      40,
    );
    assert.equal(
      s1.get("outer-row-flex").get("inner-row-flex").get("nested-row-grid").box
        ?.height,
      40,
    );
    assert.equal(s1.get("auto-abs-box").box?.height, 60);
    assert.equal(
      s1.get("auto-abs-box").get("pct-row-flex").get("pct-auto-grid").box
        ?.height,
      60,
    );
    assert.ok(
      (s1.get("auto-abs-box").get("pct-row-flex").box?.height ?? 0) > 0,
    );
  });
});
