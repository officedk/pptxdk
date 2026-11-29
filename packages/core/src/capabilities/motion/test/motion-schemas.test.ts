import assert from "node:assert/strict";

import { describe, it } from "vitest";

import {
  after,
  appear,
  breathe,
  breatheEffectSchema,
  breatheOptionsSchema,
  collapse,
  createMotionScopeHandle,
  disappear,
  easingSchema,
  effectOptionsSchema,
  effectPresetSchema,
  effectSchema,
  emphasisEffectDeclarationSchema,
  emphasisEffectSchema,
  entranceEffectDeclarationSchema,
  entranceEffectSchema,
  exitEffectDeclarationSchema,
  exitEffectSchema,
  fade,
  fadeOut,
  fillColor,
  fillColorOptionsSchema,
  floatDown,
  floatOut,
  floatUp,
  fly,
  flyOut,
  motionDirectionSchema,
  motionGranularitySchema,
  motionHexColorSchema,
  motionMomentOffsetSchema,
  motionMomentSchema,
  motionPropsSchema,
  motionScopeAuthorPropsSchema,
  motionScopeHandleSchema,
  motionScopeModeSchema,
  motionStepAuthorPropsSchema,
  motionTargetRangeSchema,
  motionTimingSchema,
  ownerMotionSchema,
  repeat,
  repeatCountSchema,
  repeatedEffectSchema,
  spin,
  spinIn,
  spinOptionsSchema,
  spinOut,
  stretch,
  wipe,
  wipeOut,
  zoom,
  zoomOut,
} from "#/capabilities/motion/motion.ts";
import {
  morphKeySchema,
  morphPropsSchema,
  parseNativeMorphToken,
} from "#/capabilities/shared/morph-api.ts";
import { createMorphScope } from "#/kernel/index.ts";

describe("Motion Zod v4 schemas & Morph handle identity", () => {
  it("validates all object effect presets, triggers, durations, delays, easing, repeat counts, and target ranges", () => {
    assert.equal(motionDirectionSchema.parse("left"), "left");
    assert.equal(effectPresetSchema.parse("fillColor"), "fillColor");
    assert.equal(motionScopeModeSchema.parse("stagger"), "stagger");
    assert.equal(
      motionGranularitySchema.parse("seriesElements"),
      "seriesElements",
    );
    assert.equal(repeatCountSchema.parse("forever"), "forever");
    assert.equal(repeatCountSchema.parse(3), 3);
    assert.equal(repeatCountSchema.safeParse(0).success, false);

    assert.deepEqual(easingSchema.parse({ accelerate: 0.3, decelerate: 0.7 }), {
      accelerate: 0.3,
      decelerate: 0.7,
    });
    assert.equal(
      easingSchema.safeParse({ accelerate: 0.6, decelerate: 0.5 }).success,
      false,
    );

    assert.deepEqual(
      motionTargetRangeSchema.parse({ type: "paragraph", start: 0, end: 2 }),
      { type: "paragraph", start: 0, end: 2 },
    );
    assert.deepEqual(
      motionTargetRangeSchema.parse({
        type: "chart",
        step: "ptInSeries",
        seriesIndex: 1,
        categoryIndex: 2,
      }),
      {
        type: "chart",
        step: "ptInSeries",
        seriesIndex: 1,
        categoryIndex: 2,
      },
    );

    const entrances = [
      appear({ delay: 25 }),
      fade({ duration: 250, delay: 50 }),
      wipe({ from: "top", by: "paragraph" }),
      zoom({ easing: { accelerate: 0.2 } }),
      fly({ from: "right", by: "word", intervalMs: 80 }),
      floatUp({ by: "letter", intervalMs: 60 }),
      floatDown({ duration: 400 }),
      spinIn({ duration: 500 }),
      stretch({ duration: 300 }),
    ] as const;

    for (const eff of entrances) {
      assert.deepEqual(entranceEffectSchema.parse(eff), eff);
      assert.deepEqual(entranceEffectDeclarationSchema.parse(eff), eff);
      assert.deepEqual(effectSchema.parse(eff), eff);
      assert.equal(exitEffectSchema.safeParse(eff).success, false);
    }

    const exits = [
      disappear({ delay: 10 }),
      fadeOut({ duration: 250, delay: 40 }),
      wipeOut({ from: "left" }),
      flyOut({ from: "right" }),
      zoomOut({ easing: { decelerate: 0.3 } }),
      floatOut({ duration: 400 }),
      spinOut({ duration: 500 }),
      collapse({ duration: 300 }),
    ] as const;

    for (const eff of exits) {
      assert.deepEqual(exitEffectSchema.parse(eff), eff);
      assert.deepEqual(exitEffectDeclarationSchema.parse(eff), eff);
      assert.deepEqual(effectSchema.parse(eff), eff);
      assert.equal(entranceEffectSchema.safeParse(eff).success, false);
      assert.equal(emphasisEffectSchema.safeParse(eff).success, false);
    }

    const spinEff = spin({ by: -90, duration: 400 });
    const breatheEff = breathe({
      period: 800,
      from: "#164E3D",
      to: "#4ADE80",
    });
    const fillEff = fillColor({
      from: "#EEEEEE",
      to: "#16324F",
      duration: 600,
    });
    assert.deepEqual(emphasisEffectSchema.parse(spinEff), spinEff);
    assert.deepEqual(breatheEffectSchema.parse(breatheEff), breatheEff);
    assert.deepEqual(emphasisEffectSchema.parse(fillEff), fillEff);
    assert.equal(motionHexColorSchema.parse("#164e3d"), "#164E3D");

    const repeatedSpin = repeat(spinEff, 2);
    const repeatedBreathe = repeat(breatheEff, "forever");
    assert.deepEqual(repeatedEffectSchema.parse(repeatedSpin), repeatedSpin);
    assert.deepEqual(
      emphasisEffectDeclarationSchema.parse(repeatedBreathe),
      repeatedBreathe,
    );

    assert.equal(
      effectOptionsSchema.safeParse({ duration: 500 }).success,
      true,
    );
    assert.equal(spinOptionsSchema.safeParse({ from: 180 }).success, true);
    assert.equal(
      fillColorOptionsSchema.safeParse({ from: "#000000", to: "#FFFFFF" })
        .success,
      true,
    );
    assert.equal(
      breatheOptionsSchema.safeParse({
        period: 800,
        from: "#164E3D",
        to: "#4ADE80",
      }).success,
      true,
    );
  });

  it("preserves runtime handle identity for MotionScopeHandle, MotionTiming, and MorphKey", () => {
    const scope = createMotionScopeHandle();
    const cue = scope.cue("ready");
    const delayed = after(cue, 120);

    assert.equal(motionScopeHandleSchema.parse(scope), scope);
    assert.deepEqual(motionMomentSchema.parse(cue), cue);
    assert.deepEqual(motionMomentOffsetSchema.parse(delayed), delayed);
    assert.deepEqual(motionTimingSchema.parse(delayed), delayed);
    assert.equal(
      motionScopeHandleSchema.safeParse({ type: "other" }).success,
      false,
    );

    assert.equal(
      motionScopeAuthorPropsSchema.parse({
        scope,
        mode: "stagger",
        each: 100,
        startAt: delayed,
        publishStart: scope.cue("begin"),
        publishEnd: cue,
      }).scope,
      scope,
    );
    assert.equal(motionStepAuthorPropsSchema.parse({ n: 2 }).n, 2);
    assert.equal(
      motionPropsSchema.safeParse({
        enter: [fade(), fly({ from: "left" })],
        emphasis: spin(),
        motion: true,
      }).success,
      true,
    );

    assert.equal(
      ownerMotionSchema.safeParse({
        steps: [
          {
            trigger: "click",
            effects: [
              {
                target: { placeholder: "title" },
                effect: fade({ duration: 300 }),
              },
            ],
          },
        ],
      }).success,
      true,
    );

    const morph = createMorphScope();
    const hero = morph.handle("hero");
    assert.equal(morphKeySchema.parse(hero), hero);
    assert.equal(morphPropsSchema.parse({ morphKey: hero }).morphKey, hero);
    assert.equal(morphKeySchema.safeParse({ label: "hero" }).success, false);
    assert.equal(parseNativeMorphToken("!!hero"), "hero");
    assert.equal(parseNativeMorphToken("!!"), undefined);
    assert.equal(parseNativeMorphToken("Hero Card"), undefined);
  });
});
