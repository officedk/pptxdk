import assert from "node:assert/strict";

import { BuildError, resolve } from "@officedk/pptxdk";
import { deck, group, line, shape, slide } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

async function expectBuildErrorCode(
  document: ReturnType<typeof deck>,
  code: string,
): Promise<void> {
  await assert.rejects(
    resolve(document),
    (error) =>
      error instanceof BuildError &&
      error.diagnostics.some((entry) => entry.code === code),
  );
}

const absolute = (
  left: number,
  top: number,
  width: number,
  height: number,
) => ({ position: "absolute" as const, left, top, width, height });

describe("Line schemas and L1 contract", () => {
  it("accepts flat line options and rejects forbidden properties through resolve", async () => {
    const valid = await resolve(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(
          line({
            id: "styled",
            routing: "curved",
            adjust: { adj1: 40000 },
            stroke: {
              color: "#2563EB",
              width: 2,
              style: "dashed",
              startArrow: "oval",
              endArrow: "triangle",
            },
            from: { id: "source", port: "right" },
            to: { id: "target", port: 0 },
          }),
          shape({ id: "source", style: absolute(100, 100, 80, 40) }),
          shape({ id: "target", style: absolute(300, 200, 80, 40) }),
        ),
      ),
    );
    assert.equal(valid.slide("s1").get("styled").kind, "line");

    for (const [label, props] of [
      ["routing", { routing: "arc" }],
      ["port", { from: { id: "source", port: -1 } }],
      ["fractional port", { from: { id: "source", port: 1.5 } }],
      ["mixed endpoint", { from: { id: "source", x: 10 } }],
      ["padding", { style: { padding: 8 } }],
      ["background", { style: { background: "#FF0000" } }],
      ["border", { style: { border: { color: "#000000" } } }],
    ] as const) {
      await assert.rejects(
        resolve(
          deck({ width: 960, height: 540 }).append(
            slide({ id: "s1" }).append(
              line({
                id: "bad",
                ...(props as Record<string, unknown>),
                style: {
                  ...absolute(10, 10, 100, 20),
                  ...(props as { style?: object }).style,
                },
              } as never),
            ),
          ),
        ),
        (error: unknown) => {
          assert(error instanceof BuildError, label);
          return true;
        },
      );
    }
  });

  it("supports single-axis zero extent in box mode while rejecting 0x0 and children", async () => {
    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s1" }).append(
        line({ id: "horiz", style: absolute(40, 80, 300, 0) }),
        line({
          id: "vert",
          stroke: {
            color: "#0F172A",
            width: 2,
            style: "dotted",
            endArrow: "stealth",
          },
          style: absolute(100, 20, 0, 180),
        }),
        group({ id: "grp" }).append(
          shape({ id: "grp-box", style: absolute(400, 40, 120, 60) }),
          line({ id: "grp-line", style: absolute(400, 120, 120, 0) }),
        ),
      ),
    );

    const res = await resolve(doc);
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
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(line({ style: absolute(10, 10, 0, 0) })),
      ),
      "invalid-style",
    );
  });

  it("resolves endpoint mode geometry, port transforms, flip direction, and rejects invalid combinations", async () => {
    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s1" }).append(
        shape({ id: "source", style: absolute(300, 200, 100, 60) }),
        line({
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
        shape({ id: "target", style: absolute(100, 50, 80, 40) }),
        line({
          id: "rotated-conn",
          from: { id: "rotated-node", port: "top" },
          to: { x: 600, y: 200 },
        }),
        shape({
          id: "rotated-node",
          style: { ...absolute(500, 100, 80, 40), rotate: 90 },
        }),
      ),
    );

    const res = await resolve(doc);
    assert.deepEqual(res.slide("s1").get("conn").box, {
      x: 140,
      y: 90,
      width: 160,
      height: 140,
    });
    assert.deepEqual(res.slide("s1").get("rotated-conn").box, {
      x: 560,
      y: 120,
      width: 40,
      height: 80,
    });

    await expectBuildErrorCode(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(line({ from: { x: 0, y: 0 } })),
      ),
      "invalid-prop",
    );

    await expectBuildErrorCode(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(
          line({
            from: { x: 0, y: 0 },
            to: { x: 100, y: 50 },
            style: { width: 100 },
          }),
        ),
      ),
      "invalid-style",
    );

    await expectBuildErrorCode(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(
          shape({ id: "a", style: absolute(10, 10, 40, 40) }),
          line({ from: { id: "a", port: 4 }, to: { x: 200, y: 200 } }),
        ),
      ),
      "invalid-prop",
    );

    await expectBuildErrorCode(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(
          shape({ id: "a", style: absolute(10, 10, 40, 40) }),
          line({
            from: { id: "logical", port: "right" },
            to: { x: 200, y: 200 },
          }),
        ),
      ),
      "broken-reference",
    );
  });

  it("resolves ECMA-376 connection sites >= 4 on preset octagon (with flip/rotate) and rejects out-of-range port 8", async () => {
    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s1" }).append(
        shape({
          id: "oct",
          geometry: "octagon",
          style: absolute(100, 100, 100, 100),
        }),
        line({ id: "l4", from: { id: "oct", port: 4 }, to: { x: 0, y: 200 } }),
        line({
          id: "l7",
          from: { id: "oct", port: 7 },
          to: { x: 300, y: 100 },
        }),
        shape({
          id: "oct-rot",
          geometry: "octagon",
          style: { ...absolute(400, 100, 100, 100), flipH: true, rotate: 90 },
        }),
        line({
          id: "l4-rot",
          from: { id: "oct-rot", port: 4 },
          to: { x: 450, y: 50 },
        }),
      ),
    );
    const res = await resolve(doc);
    const l4Box = res.slide("s1").get("l4").box!;
    assert.equal(l4Box.x, 0);
    assert.ok(Math.abs(l4Box.width - 100) < 0.01);
    assert.ok(Math.abs(l4Box.y - 170.711) < 0.05);

    const l7Box = res.slide("s1").get("l7").box!;
    assert.ok(Math.abs(l7Box.x - 170.711) < 0.05);
    assert.equal(l7Box.y, 100);
    assert.equal(l7Box.height, 0);

    const l4RotBox = res.slide("s1").get("l4-rot").box!;
    assert.ok(Math.abs(l4RotBox.x - 429.289) < 0.05);
    assert.ok(Math.abs(l4RotBox.y - 50) < 0.01);
    assert.ok(Math.abs(l4RotBox.height - 150) < 0.05);

    await expectBuildErrorCode(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(
          shape({
            id: "oct",
            geometry: "octagon",
            style: absolute(100, 100, 100, 100),
          }),
          line({ from: { id: "oct", port: 8 }, to: { x: 300, y: 200 } }),
        ),
      ),
      "invalid-prop",
    );
  });
});
