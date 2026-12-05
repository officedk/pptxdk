import assert from "node:assert/strict";

import { boxCapability, createBoxNode } from "@pptxdk/core/capabilities/box";
import {
  groupCapability,
  createGroupNode,
} from "@pptxdk/core/capabilities/group";
import {
  createLineNode,
  lineAdjustSchema,
  lineCapability,
  lineDeclarationPropsSchema,
  lineEndpointSchema,
  linePortSchema,
  lineRoutingSchema,
  lineStrokeSchema,
  lineStrokeValueSchema,
  lineStyleSchema,
} from "@pptxdk/core/capabilities/line";
import {
  shapeCapability,
  createShapeNode,
} from "@pptxdk/core/capabilities/shape";
import { BuildError } from "@pptxdk/core/kernel";
import { createDeckNode, createSlideNode } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { describe, it } from "vitest";

const resolveLineDeck = createResolver([
  lineCapability,
  shapeCapability,
  boxCapability,
  groupCapability,
]);

async function expectBuildErrorCode(
  fn: () => Promise<unknown>,
  code: string,
): Promise<void> {
  await assert.rejects(
    fn,
    (error) =>
      error instanceof BuildError &&
      error.diagnostics.some((entry) => entry.code === code),
  );
}

describe("Line schemas and L1 contract", () => {
  it("validates Line flat schemas and rejects forbidden properties", () => {
    assert.equal(lineRoutingSchema.safeParse("straight").success, true);
    assert.equal(lineRoutingSchema.safeParse("elbow").success, true);
    assert.equal(lineRoutingSchema.safeParse("curved").success, true);
    assert.equal(lineRoutingSchema.safeParse("arc").success, false);

    assert.equal(linePortSchema.safeParse("top").success, true);
    assert.equal(linePortSchema.safeParse(2).success, true);
    assert.equal(linePortSchema.safeParse(-1).success, false);
    assert.equal(linePortSchema.safeParse(1.5).success, false);

    assert.equal(
      lineEndpointSchema.safeParse({ id: "node-a", port: "right" }).success,
      true,
    );
    assert.equal(lineEndpointSchema.safeParse({ x: 10, y: 20 }).success, true);
    assert.equal(
      lineEndpointSchema.safeParse({ id: "node-a", x: 10 }).success,
      false,
    );

    assert.equal(
      lineStrokeSchema.safeParse({
        color: "#2563EB",
        width: 2,
        style: "dashed",
        startArrow: "oval",
        endArrow: "triangle",
      }).success,
      true,
    );
    assert.equal(lineStrokeValueSchema.safeParse("none").success, true);
    assert.equal(lineAdjustSchema.safeParse({ adj1: 35000 }).success, true);
    assert.equal(lineAdjustSchema.safeParse({ adj: 35000 }).success, false);

    assert.equal(
      lineStyleSchema.safeParse({
        position: "absolute",
        left: 20,
        top: 40,
        width: 200,
        height: 0,
        opacity: 0.8,
      }).success,
      true,
    );
    assert.equal(lineStyleSchema.safeParse({ padding: 8 }).success, false);
    assert.equal(
      lineStyleSchema.safeParse({ background: "#FF0000" }).success,
      false,
    );
    assert.equal(
      lineStyleSchema.safeParse({ border: { color: "#000000" } }).success,
      false,
    );

    assert.equal(
      lineDeclarationPropsSchema.safeParse({
        routing: "elbow",
        adjust: { adj1: 50000 },
        stroke: { color: "accent1", width: 2, endArrow: "arrow" },
        from: { id: "a", port: "right" },
        to: { id: "b", port: "left" },
        style: { opacity: 0.9 },
      }).success,
      true,
    );
  });

  it("supports single-axis zero extent in box mode while rejecting 0x0 and children", async () => {
    const doc = createDeckNode({ width: 960, height: 540 }).append(
      createSlideNode({ id: "s1" }).append(
        createLineNode({
          id: "horiz",
          style: {
            position: "absolute",
            left: 40,
            top: 80,
            width: 300,
            height: 0,
          },
        }),
        createLineNode({
          id: "vert",
          stroke: {
            color: "#0F172A",
            width: 2,
            style: "dotted",
            endArrow: "stealth",
          },
          style: {
            position: "absolute",
            left: 100,
            top: 20,
            width: 0,
            height: 180,
          },
        }),
        createGroupNode({ id: "grp" }).append(
          createShapeNode({
            id: "grp-box",
            style: {
              position: "absolute",
              left: 400,
              top: 40,
              width: 120,
              height: 60,
            },
          }),
          createLineNode({
            id: "grp-line",
            style: {
              position: "absolute",
              left: 400,
              top: 120,
              width: 120,
              height: 0,
            },
          }),
        ),
      ),
    );

    const res = await resolveLineDeck(doc);
    assert.deepEqual(res.slide("s1").get("horiz").box, {
      x: 40,
      y: 80,
      width: 300,
      height: 0,
    });
    assert.deepEqual(res.slide("s1").get("vert").box, {
      x: 100,
      y: 20,
      width: 0,
      height: 180,
    });
    assert.equal(res.slide("s1").get("horiz").objects[0]?.kind, "line");

    await expectBuildErrorCode(
      () =>
        resolveLineDeck(
          createDeckNode({ width: 960, height: 540 }).append(
            createSlideNode({ id: "s1" }).append(
              createLineNode({
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 0,
                  height: 0,
                },
              }),
            ),
          ),
        ),
      "invalid-style",
    );
  });

  it("resolves endpoint mode geometry, port transforms, flip direction, and rejects invalid combinations", async () => {
    const doc = createDeckNode({ width: 960, height: 540 }).append(
      createSlideNode({ id: "s1" }).append(
        createShapeNode({
          id: "source",
          style: {
            position: "absolute",
            left: 300,
            top: 200,
            width: 100,
            height: 60,
          },
        }),
        // Forward ref + reverse quadrant (x2 < x1, y2 < y1 => flipH=true, flipV=true)
        createLineNode({
          id: "conn",
          routing: "curved",
          adjust: { adj1: 40000 },
          stroke: {
            color: "#DC2626",
            width: 2,
            startArrow: "oval",
            endArrow: "triangle",
          },
          from: { id: "source", port: "left" },
          to: { id: "target", port: "bottom" },
        }),
        createShapeNode({
          id: "target",
          style: {
            position: "absolute",
            left: 100,
            top: 50,
            width: 80,
            height: 40,
          },
        }),
        createLineNode({
          id: "rotated-conn",
          from: { id: "rotated-node", port: "top" },
          to: { x: 600, y: 200 },
        }),
        createShapeNode({
          id: "rotated-node",
          style: {
            position: "absolute",
            left: 500,
            top: 100,
            width: 80,
            height: 40,
            rotate: 90,
          },
        }),
      ),
    );

    const res = await resolveLineDeck(doc);
    // source.left = (300, 230); target.bottom = (140, 90)
    assert.deepEqual(res.slide("s1").get("conn").box, {
      x: 140,
      y: 90,
      width: 160,
      height: 140,
    });
    // rotated-node center=(540, 120), local top=(0, -20) rotated +90 deg clockwise => (+20, 0) => (560, 120)
    assert.deepEqual(res.slide("s1").get("rotated-conn").box, {
      x: 560,
      y: 120,
      width: 40,
      height: 80,
    });

    // Single endpoint rejected
    await expectBuildErrorCode(
      () =>
        resolveLineDeck(
          createDeckNode({ width: 960, height: 540 }).append(
            createSlideNode({ id: "s1" }).append(
              createLineNode({ from: { x: 0, y: 0 } }),
            ),
          ),
        ),
      "invalid-prop",
    );

    // Endpoint + manual width/left rejected
    await expectBuildErrorCode(
      () =>
        resolveLineDeck(
          createDeckNode({ width: 960, height: 540 }).append(
            createSlideNode({ id: "s1" }).append(
              createLineNode({
                from: { x: 0, y: 0 },
                to: { x: 100, y: 50 },
                style: { width: 100 },
              }),
            ),
          ),
        ),
      "invalid-style",
    );

    // Out of bounds numeric port rejected
    await expectBuildErrorCode(
      () =>
        resolveLineDeck(
          createDeckNode({ width: 960, height: 540 }).append(
            createSlideNode({ id: "s1" }).append(
              createShapeNode({
                id: "a",
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 40,
                  height: 40,
                },
              }),
              createLineNode({
                from: { id: "a", port: 4 },
                to: { x: 200, y: 200 },
              }),
            ),
          ),
        ),
      "invalid-prop",
    );

    // Non-native Box rejected as broken-reference
    await expectBuildErrorCode(
      () =>
        resolveLineDeck(
          createDeckNode({ width: 960, height: 540 }).append(
            createSlideNode({ id: "s1" }).append(
              createBoxNode({
                id: "logical",
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 40,
                  height: 40,
                },
              }),
              createLineNode({
                from: { id: "logical", port: "right" },
                to: { x: 200, y: 200 },
              }),
            ),
          ),
        ),
      "broken-reference",
    );
  });

  it("resolves ECMA-376 connection sites >= 4 on preset octagon (with flip/rotate) and rejects out-of-range port 8", async () => {
    // Octagon 100x100 at (100, 100) with default adj=29289:
    // x1 = 29.289px, x2 = 70.711px, y2 = 70.711px
    // ECMA-376 octagon sites:
    // 4: (l, y2) = (100, 170.711), 5: (l, x1) = (100, 129.289),
    // 6: (x1, t) = (129.289, 100), 7: (x2, t) = (170.711, 100)
    const doc = createDeckNode({ width: 960, height: 540 }).append(
      createSlideNode({ id: "s1" }).append(
        createShapeNode({
          id: "oct",
          geometry: "octagon",
          style: {
            position: "absolute",
            left: 100,
            top: 100,
            width: 100,
            height: 100,
          },
        }),
        createLineNode({
          id: "l4",
          from: { id: "oct", port: 4 },
          to: { x: 0, y: 200 },
        }),
        createLineNode({
          id: "l7",
          from: { id: "oct", port: 7 },
          to: { x: 300, y: 100 },
        }),
        createShapeNode({
          id: "oct-rot",
          geometry: "octagon",
          style: {
            position: "absolute",
            left: 400,
            top: 100,
            width: 100,
            height: 100,
            flipH: true,
            rotate: 90,
          },
        }),
        createLineNode({
          id: "l4-rot",
          from: { id: "oct-rot", port: 4 },
          to: { x: 450, y: 50 },
        }),
      ),
    );
    const res = await resolveLineDeck(doc);
    // site 4 on unrotated 100x100 octagon at (100,100): (100, ~170.711) -> box to (0, 200) has x=0, width=100
    const l4Box = res.slide("s1").get("l4").box!;
    assert.equal(l4Box.x, 0);
    assert.ok(Math.abs(l4Box.width - 100) < 0.01);
    assert.ok(Math.abs(l4Box.y - 170.711) < 0.05);

    // site 7 on unrotated 100x100 octagon at (100,100): (~170.711, 100) -> box to (300, 100) has y=100, height=0
    const l7Box = res.slide("s1").get("l7").box!;
    assert.ok(Math.abs(l7Box.x - 170.711) < 0.05);
    assert.equal(l7Box.y, 100);
    assert.equal(l7Box.height, 0);

    // site 4 local (-50, +20.711) -> flipH (+50, +20.711) -> rotate 90deg (-20.711, +50) -> world (429.289, 200)
    const l4RotBox = res.slide("s1").get("l4-rot").box!;
    assert.ok(Math.abs(l4RotBox.x - 429.289) < 0.05);
    assert.ok(Math.abs(l4RotBox.y - 50) < 0.01);
    assert.ok(Math.abs(l4RotBox.height - 150) < 0.05);

    // Out-of-bounds port 8 on 8-site octagon rejected
    await expectBuildErrorCode(
      () =>
        resolveLineDeck(
          createDeckNode({ width: 960, height: 540 }).append(
            createSlideNode({ id: "s1" }).append(
              createShapeNode({
                id: "oct",
                geometry: "octagon",
                style: {
                  position: "absolute",
                  left: 100,
                  top: 100,
                  width: 100,
                  height: 100,
                },
              }),
              createLineNode({
                from: { id: "oct", port: 8 },
                to: { x: 300, y: 200 },
              }),
            ),
          ),
        ),
      "invalid-prop",
    );
  });
});
