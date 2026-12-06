import assert from "node:assert/strict";

import {
  BuildError,
  appear,
  createMotionScopeHandle,
  fade,
  fillColor,
  fly,
  repeat,
  resolve,
  spin,
  spinOptionsSchema,
  wipeOut,
} from "@officedk/pptxdk";
import {
  deck,
  motionScope,
  shape,
  slide,
  step,
} from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

const absolute = (
  left: number,
  top: number,
  width: number,
  height: number,
) => ({
  position: "absolute" as const,
  left,
  top,
  width,
  height,
});

async function expectResolveError(document: ReturnType<typeof deck>) {
  await assert.rejects(
    resolve(document),
    (error: unknown) => error instanceof BuildError,
  );
}

describe("Motion authoring schemas", () => {
  it("accepts effect presets, triggers, durations, delays, easing, repeat counts, and target ranges", async () => {
    const scope = createMotionScopeHandle();
    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s1" }).append(
        step({ n: 1 }).append(
          shape("Hero", {
            id: "hero",
            style: absolute(10, 10, 120, 40),
            enter: fade({ duration: 250, delay: 50 }),
            emphasis: repeat(spin({ by: -90, duration: 400 }), 2),
            exit: wipeOut({ from: "left" }),
          }),
          shape("Zoom", {
            id: "zoom",
            style: absolute(10, 80, 120, 40),
            enter: fly({ from: "right", by: "word", intervalMs: 80 }),
          }),
        ),
        motionScope(scope).append(
          shape("Scoped", {
            id: "scoped",
            style: absolute(200, 10, 120, 40),
            enter: appear({ delay: 25 }),
          }),
        ),
        shape("More", {
          id: "more",
          style: { ...absolute(200, 80, 120, 40), background: "#EEEEEE" },
          emphasis: fillColor({
            from: "#EEEEEE",
            to: "#16324F",
            duration: 600,
          }),
        }),
      ),
    );
    const resolution = await resolve(doc);
    assert.equal(resolution.slides.length, 1);
    assert.equal(spinOptionsSchema.safeParse({ from: 180 }).success, true);
    assert.equal(spinOptionsSchema.safeParse({ from: "180" }).success, false);
  });

  it("rejects invalid effects, repeated counts, easing, scope handles, and step numbers through resolve", async () => {
    const cases = [
      repeat(fade(), 0),
      fade({ easing: { accelerate: 0.6, decelerate: 0.5 } }),
      wipeOut({ from: "diagonal" as never }),
      fade({ duration: -1 }),
      spin({ by: "x" as never }),
    ];
    for (const effect of cases) {
      await expectResolveError(
        deck().append(
          slide({ id: "s1" }).append(
            shape("Animated", {
              id: "a",
              style: absolute(10, 10, 80, 20),
              enter: effect as never,
            }),
          ),
        ),
      );
    }

    await expectResolveError(
      deck().append(
        slide({ id: "s1" }).append(
          step({ n: 0 }).append(
            shape("Animated", {
              id: "a",
              style: absolute(10, 10, 80, 20),
              enter: fade(),
            }),
          ),
        ),
      ),
    );

    await expectResolveError(
      deck().append(
        slide({ id: "s1" }).append(
          motionScope({ type: "other" } as never).append(
            shape("Scoped", {
              id: "s",
              style: absolute(10, 10, 80, 20),
              enter: fade(),
            }),
          ),
        ),
      ),
    );
  });
});
