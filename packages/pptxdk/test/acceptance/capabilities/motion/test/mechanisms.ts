import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import type { ImportDiagnostic } from "@officedk/pptxdk";
import {
  after,
  appear,
  breathe,
  fade,
  fadeOut,
  fillColor,
  floatDown,
  floatUp,
  fly,
  repeat,
  spin,
  spinIn,
  stretch,
  wipe,
  zoom,
} from "@officedk/pptxdk";
import { transitions } from "@officedk/pptxdk";
import {
  createMotionScopeHandle,
  defineSlideLayout,
  font,
} from "@officedk/pptxdk";
import { createMorphScope } from "@officedk/pptxdk";
import {
  chart as documentChart,
  deck,
  group as documentGroup,
  motionScope,
  paragraph,
  shape,
  slide,
  slideLayout,
  slideMaster,
  step,
  text,
} from "@officedk/pptxdk/vanilla";
import type {
  FileAnimationEffect,
  FileAnimationStep,
} from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import {
  runScenarioRoundtrip,
  type CapabilityScenario,
  type NativeRoundtripAssertContext,
} from "../../../acceptance-runner.ts";
import { Chart } from "../../../adapters.ts";
import { Group } from "../../../adapters.ts";
import { MotionScope, Step } from "../../../adapters.ts";
import { Shape } from "../../../adapters.ts";
import { P, Text } from "../../../adapters.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import type { ExhaustiveMechanismVerificationMap } from "../../../mechanism-verification.ts";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const motionMorphScope = createMorphScope();
const morphCardKey = motionMorphScope.handle("morph-card");

const motionMasterLayout = defineSlideLayout({
  id: "motion-layout",
  name: "Motion Layout",
  type: "title",
  showMasterPlaceholderAnimations: true,
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 32,
        top: 20,
        width: 320,
        height: 48,
      },
    },
  },
  motion: {
    steps: [
      {
        trigger: "auto",
        effects: [
          {
            target: { placeholder: "title" },
            effect: fade({ duration: 250 }),
          },
          {
            target: { placeholder: "title" },
            effect: repeat(fade({ duration: 200 }), 2),
          },
          {
            target: { placeholder: "title" },
            effect: repeat(
              breathe({ period: 800, from: "#164E3D", to: "#4ADE80" }),
              "forever",
            ),
          },
          {
            target: { placeholder: "title" },
            effect: repeat(fadeOut({ duration: 200 }), 2),
          },
        ],
      },
    ],
  },
});

export const motionRoundtripScenario: CapabilityScenario = {
  id: "mechanism-motion-roundtrip",
  capability: "motion",
  description:
    "Dual-author Transitional scenario covering all 11 motion presets, Step click groups, MotionScope sequence/stagger/after(cue), word/paragraph/chart granularity, Group spin, !!morph continuity, and master/layout timing ownership through import roundtrip.",
  visualCheckpoints: [
    "Static canvas pages render all shapes, text, group, and chart with zero diagnostics regardless of animations.",
  ],
  nativeCheckpoints: [
    "Initial and roundtrip PPTX retain all 11 animation presets, click steps, after(cue) startAfter dependencies, word/paragraph/chart builds, master/layout timing, and !!morph continuity.",
  ],
  jsx() {
    const scopeA = createMotionScopeHandle();
    const scopeB = createMotionScopeHandle();
    return createElement(
      Deck,
      { width: 640, height: 360, style: { fontFamily: jostFont } },
      createElement(
        SlideMaster,
        {
          id: "motion-master",
          name: "Motion Master",
          placeholders: {
            ftr: {
              type: "ftr",
              style: {
                position: "absolute",
                left: 32,
                top: 316,
                width: 200,
                height: 24,
              },
            },
          },
          motion: {
            steps: [
              {
                trigger: "click",
                effects: [
                  {
                    target: { placeholder: "ftr" },
                    effect: wipe({ from: "left", duration: 200 }),
                  },
                  {
                    target: { placeholder: "ftr" },
                    effect: repeat(fade({ duration: 200 }), 2),
                  },
                  {
                    target: { placeholder: "ftr" },
                    effect: repeat(
                      breathe({
                        period: 800,
                        from: "#164E3D",
                        to: "#4ADE80",
                      }),
                      "forever",
                    ),
                  },
                  {
                    target: { placeholder: "ftr" },
                    effect: repeat(fadeOut({ duration: 200 }), 2),
                  },
                ],
              },
            ],
          },
        },
        createElement(SlideLayout, { layout: motionMasterLayout }),
      ),
      createElement(
        Slide,
        {
          id: "motion-slide-1",
          layout: motionMasterLayout,
          showMasterPlaceholderAnimations: true,
        },
        createElement(
          MotionScope,
          { scope: scopeA },
          createElement(Shape, {
            id: "fade-shape",
            enter: fade({ duration: 200, delay: 20 }),
            emphasis: fillColor({
              from: "#2563EB",
              to: "#10B981",
              duration: 300,
            }),
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 80,
              height: 44,
              background: "#2563EB",
            },
          }),
          createElement(Shape, {
            id: "wipe-shape",
            enter: wipe({ from: "right", duration: 220 }),
            style: {
              position: "absolute",
              left: 116,
              top: 24,
              width: 80,
              height: 44,
              background: "#0284C7",
            },
          }),
          createElement(Shape, {
            id: "zoom-shape",
            enter: zoom({ duration: 240 }),
            style: {
              position: "absolute",
              left: 208,
              top: 24,
              width: 80,
              height: 44,
              background: "#059669",
            },
          }),
          createElement(Shape, {
            id: "fly-shape",
            enter: fly({ from: "bottom", duration: 260 }),
            style: {
              position: "absolute",
              left: 300,
              top: 24,
              width: 80,
              height: 44,
              background: "#D97706",
            },
          }),
          createElement(
            Text,
            {
              id: "words-text",
              enter: fade({ by: "word", intervalMs: 50, duration: 180 }),
              style: {
                position: "absolute",
                left: 24,
                top: 148,
                width: 220,
                height: 48,
                fontFamily: jostFont,
                fontSize: 14,
              },
            },
            "Motion word iterate",
          ),
        ),
        createElement(
          MotionScope,
          { scope: scopeB, startAt: after(scopeA.end, 40) },
          createElement(Shape, {
            id: "float-up-shape",
            enter: floatUp({ duration: 220 }),
            style: {
              position: "absolute",
              left: 24,
              top: 84,
              width: 80,
              height: 44,
              background: "#7C3AED",
            },
          }),
          createElement(Shape, {
            id: "float-down-shape",
            enter: floatDown({ duration: 220 }),
            style: {
              position: "absolute",
              left: 116,
              top: 84,
              width: 80,
              height: 44,
              background: "#9333EA",
            },
          }),
          createElement(Shape, {
            id: "spin-in-shape",
            enter: spinIn({ duration: 280 }),
            style: {
              position: "absolute",
              left: 208,
              top: 84,
              width: 80,
              height: 44,
              background: "#DB2777",
            },
          }),
          createElement(Shape, {
            id: "stretch-shape",
            enter: stretch({ duration: 240 }),
            emphasis: repeat(
              breathe({ period: 800, from: "#164E3D", to: "#4ADE80" }),
              2,
            ),
            style: {
              position: "absolute",
              left: 300,
              top: 84,
              width: 80,
              height: 44,
              background: "#164E3D",
            },
          }),
        ),
        createElement(
          Step,
          { n: 1 },
          createElement(
            Text,
            {
              id: "para-text",
              enter: fade({ by: "paragraph", duration: 200 }),
              style: {
                position: "absolute",
                left: 24,
                top: 206,
                width: 220,
                height: 60,
                fontFamily: jostFont,
                fontSize: 14,
              },
            },
            createElement(P, null, "Para one"),
            createElement(P, null, "Para two"),
          ),
          createElement(
            Group,
            { id: "spin-group", emphasis: spin({ by: 90, duration: 300 }) },
            createElement(Shape, {
              id: "group-member",
              enter: fade({ duration: 150 }),
              style: {
                position: "absolute",
                left: 410,
                top: 24,
                width: 80,
                height: 44,
                background: "#F59E0B",
              },
            }),
          ),
        ),
        createElement(
          Step,
          { n: 2 },
          createElement(Chart, {
            id: "motion-chart",
            enter: fade({ by: "series", duration: 140 }),
            axes: {
              cat: { kind: "category" },
              val: { kind: "value" },
            },
            groups: [
              {
                kind: "column",
                axes: { category: "cat", value: "val" },
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [
                  { name: "S1", values: [10, 20] },
                  { name: "S2", values: [15, 25] },
                ],
              },
            ],
            style: {
              position: "absolute",
              left: 280,
              top: 148,
              width: 240,
              height: 150,
            },
          }),
          createElement(Shape, {
            id: "morph-card-1",
            morphKey: morphCardKey,
            enter: appear(),
            exit: fadeOut({ duration: 200 }),
            style: {
              position: "absolute",
              left: 530,
              top: 24,
              width: 80,
              height: 44,
              background: "#3B82F6",
            },
          }),
        ),
      ),
      createElement(
        Slide,
        {
          id: "motion-slide-2",
          layout: motionMasterLayout,
          transition: transitions.morph({
            duration: 600,
            by: "object",
            fallback: transitions.fade(),
          }),
        },
        createElement(Shape, {
          id: "morph-card-2",
          morphKey: morphCardKey,
          style: {
            position: "absolute",
            left: 440,
            top: 180,
            width: 140,
            height: 80,
            background: "#3B82F6",
          },
        }),
      ),
    );
  },
  document() {
    const scopeA = createMotionScopeHandle();
    const scopeB = createMotionScopeHandle();
    return deck({
      width: 640,
      height: 360,
      style: { fontFamily: jostFont },
    }).append(
      slideMaster({
        id: "motion-master",
        name: "Motion Master",
        placeholders: {
          ftr: {
            type: "ftr",
            style: {
              position: "absolute",
              left: 32,
              top: 316,
              width: 200,
              height: 24,
            },
          },
        },
        motion: {
          steps: [
            {
              trigger: "click",
              effects: [
                {
                  target: { placeholder: "ftr" },
                  effect: wipe({ from: "left", duration: 200 }),
                },
                {
                  target: { placeholder: "ftr" },
                  effect: repeat(fade({ duration: 200 }), 2),
                },
                {
                  target: { placeholder: "ftr" },
                  effect: repeat(
                    breathe({
                      period: 800,
                      from: "#164E3D",
                      to: "#4ADE80",
                    }),
                    "forever",
                  ),
                },
                {
                  target: { placeholder: "ftr" },
                  effect: repeat(fadeOut({ duration: 200 }), 2),
                },
              ],
            },
          ],
        },
      }).append(slideLayout(motionMasterLayout)),
      slide({
        id: "motion-slide-1",
        layout: motionMasterLayout,
        showMasterPlaceholderAnimations: true,
      }).append(
        motionScope(scopeA).append(
          shape({
            id: "fade-shape",
            enter: fade({ duration: 200, delay: 20 }),
            emphasis: fillColor({
              from: "#2563EB",
              to: "#10B981",
              duration: 300,
            }),
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 80,
              height: 44,
              background: "#2563EB",
            },
          }),
          shape({
            id: "wipe-shape",
            enter: wipe({ from: "right", duration: 220 }),
            style: {
              position: "absolute",
              left: 116,
              top: 24,
              width: 80,
              height: 44,
              background: "#0284C7",
            },
          }),
          shape({
            id: "zoom-shape",
            enter: zoom({ duration: 240 }),
            style: {
              position: "absolute",
              left: 208,
              top: 24,
              width: 80,
              height: 44,
              background: "#059669",
            },
          }),
          shape({
            id: "fly-shape",
            enter: fly({ from: "bottom", duration: 260 }),
            style: {
              position: "absolute",
              left: 300,
              top: 24,
              width: 80,
              height: 44,
              background: "#D97706",
            },
          }),
          text("Motion word iterate", {
            id: "words-text",
            enter: fade({ by: "word", intervalMs: 50, duration: 180 }),
            style: {
              position: "absolute",
              left: 24,
              top: 148,
              width: 220,
              height: 48,
              fontFamily: jostFont,
              fontSize: 14,
            },
          }),
        ),
        motionScope(scopeB, { startAt: after(scopeA.end, 40) }).append(
          shape({
            id: "float-up-shape",
            enter: floatUp({ duration: 220 }),
            style: {
              position: "absolute",
              left: 24,
              top: 84,
              width: 80,
              height: 44,
              background: "#7C3AED",
            },
          }),
          shape({
            id: "float-down-shape",
            enter: floatDown({ duration: 220 }),
            style: {
              position: "absolute",
              left: 116,
              top: 84,
              width: 80,
              height: 44,
              background: "#9333EA",
            },
          }),
          shape({
            id: "spin-in-shape",
            enter: spinIn({ duration: 280 }),
            style: {
              position: "absolute",
              left: 208,
              top: 84,
              width: 80,
              height: 44,
              background: "#DB2777",
            },
          }),
          shape({
            id: "stretch-shape",
            enter: stretch({ duration: 240 }),
            emphasis: repeat(
              breathe({ period: 800, from: "#164E3D", to: "#4ADE80" }),
              2,
            ),
            style: {
              position: "absolute",
              left: 300,
              top: 84,
              width: 80,
              height: 44,
              background: "#164E3D",
            },
          }),
        ),
        step({ n: 1 }).append(
          text([paragraph("Para one"), paragraph("Para two")], {
            id: "para-text",
            enter: fade({ by: "paragraph", duration: 200 }),
            style: {
              position: "absolute",
              left: 24,
              top: 206,
              width: 220,
              height: 60,
              fontFamily: jostFont,
              fontSize: 14,
            },
          }),
          documentGroup({
            id: "spin-group",
            emphasis: spin({ by: 90, duration: 300 }),
          }).append(
            shape({
              id: "group-member",
              enter: fade({ duration: 150 }),
              style: {
                position: "absolute",
                left: 410,
                top: 24,
                width: 80,
                height: 44,
                background: "#F59E0B",
              },
            }),
          ),
        ),
        step({ n: 2 }).append(
          documentChart({
            id: "motion-chart",
            enter: fade({ by: "series", duration: 140 }),
            axes: {
              cat: { kind: "category" },
              val: { kind: "value" },
            },
            groups: [
              {
                kind: "column",
                axes: { category: "cat", value: "val" },
                data: { kind: "shared-categories", categories: ["A", "B"] },
                series: [
                  { name: "S1", values: [10, 20] },
                  { name: "S2", values: [15, 25] },
                ],
              },
            ],
            style: {
              position: "absolute",
              left: 280,
              top: 148,
              width: 240,
              height: 150,
            },
          }),
          shape({
            id: "morph-card-1",
            morphKey: morphCardKey,
            enter: appear(),
            exit: fadeOut({ duration: 200 }),
            style: {
              position: "absolute",
              left: 530,
              top: 24,
              width: 80,
              height: 44,
              background: "#3B82F6",
            },
          }),
        ),
      ),
      slide({
        id: "motion-slide-2",
        layout: motionMasterLayout,
        transition: transitions.morph({
          duration: 600,
          by: "object",
          fallback: transitions.fade(),
        }),
      }).append(
        shape({
          id: "morph-card-2",
          morphKey: morphCardKey,
          style: {
            position: "absolute",
            left: 440,
            top: 180,
            width: 140,
            height: 80,
            background: "#3B82F6",
          },
        }),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 2);
  },
};

type FallbackImportDiagnostic = Extract<
  ImportDiagnostic,
  { readonly code: "compatibility-fallback" }
>;

/**
 * Injects a paragraph range into master timing and a chart range into layout timing, then imports
 * the mutated package. Both declarations are native builds a layout or master placeholder cannot
 * carry, so importing must diagnose the fallback and keep each effect as a whole-object animation.
 */
async function assertOwnerRangeImportFallback(
  context: NativeRoundtripAssertContext,
): Promise<void> {
  if (context.stage !== "initial") return;
  const master = context.validation.masters?.[0];
  const layout = master?.layouts[0];
  assert.ok(master !== undefined && layout !== undefined, "owner timing parts");
  const parts = unzipSync(context.pptx);
  const injectRange = (part: string, rangeXml: string): void => {
    const bytes = parts[part];
    assert.ok(bytes !== undefined, `${part} exists`);
    const xml = strFromU8(bytes);
    const timingStart = xml.indexOf("<p:timing>");
    const timingEnd = xml.indexOf("</p:timing>", timingStart);
    assert.ok(
      timingStart >= 0 && timingEnd > timingStart,
      `${part} timing exists`,
    );
    const timing = xml.slice(timingStart, timingEnd);
    const ranged = timing.replace(
      /(<p:spTgt\b[^>]*>)(<\/p:spTgt>)/u,
      `$1${rangeXml}$2`,
    );
    assert.notEqual(ranged, timing, `${part} has an animated object target`);
    parts[part] = strToU8(
      xml.slice(0, timingStart) + ranged + xml.slice(timingEnd),
    );
  };
  injectRange(master.part, '<p:txEl><p:pRg st="0" end="0"/></p:txEl>');
  injectRange(
    layout.part,
    '<p:graphicEl><a:chart seriesIdx="0" categoryIdx="0" bldStep="category"/></p:graphicEl>',
  );

  const roundtrip = await runScenarioRoundtrip(zipSync(parts), { pages: [] });
  const fallbacks = roundtrip.importReport.diagnostics.filter(
    (diagnostic): diagnostic is FallbackImportDiagnostic =>
      diagnostic.code === "compatibility-fallback",
  );
  assert.equal(
    fallbacks.length,
    2,
    `owner range diagnostics: ${JSON.stringify(roundtrip.importReport.diagnostics)}`,
  );
  const fallbackFor = (part: string): FallbackImportDiagnostic => {
    const diagnostic = fallbacks.find(
      (candidate) => candidate.location.part === part,
    );
    assert.ok(diagnostic !== undefined, `${part} fallback diagnostic`);
    return diagnostic;
  };
  const masterFallback = fallbackFor(master.part);
  assert.equal(masterFallback.preferredMechanism, "paragraph-build");
  const layoutFallback = fallbackFor(layout.part);
  assert.equal(layoutFallback.preferredMechanism, "chart-build:category");
  for (const fallback of [masterFallback, layoutFallback]) {
    assert.equal(fallback.selectedFallback, "whole-object-animation");
    assert.equal(fallback.loss.lost, "native-mechanism");
    assert.equal(fallback.loss.retainedAs, "whole-object animation");
  }

  assert.deepEqual(
    roundtrip.validation.errors,
    [],
    "owner range fallback rebuilt PPTX validation",
  );
  const effectsOf = (
    animations: readonly FileAnimationStep[] | undefined,
  ): readonly FileAnimationEffect[] =>
    animations?.flatMap((step) => step.effects) ?? [];
  const masterEffects = effectsOf(
    roundtrip.validation.masters?.[0]?.animations,
  );
  const masterPrimary = masterEffects.find(
    (effect) => effect.preset === "wipe",
  );
  assert.ok(masterPrimary !== undefined);
  assert.equal(masterPrimary.targetRange, undefined);
  assert.equal(masterPrimary.nativeBuild, undefined);
  assert.ok(masterEffects.every((effect) => effect.targetRange === undefined));
  const layoutEffects = effectsOf(
    roundtrip.validation.masters?.[0]?.layouts[0]?.animations,
  );
  const layoutPrimary = layoutEffects.find(
    (effect) => effect.preset === "fade",
  );
  assert.ok(layoutPrimary !== undefined);
  assert.equal(layoutPrimary.targetRange, undefined);
  assert.equal(layoutPrimary.nativeBuild, undefined);
  assert.ok(layoutEffects.every((effect) => effect.targetRange === undefined));
}

type MotionMechanismKey =
  | "motion-appear"
  | "motion-fade"
  | "motion-wipe"
  | "motion-zoom"
  | "motion-fly"
  | "motion-float"
  | "motion-spin-in"
  | "motion-stretch"
  | "motion-spin"
  | "motion-breathe"
  | "motion-fill-color"
  | "motion-exit"
  | "motion-choreography";

function allEffectsOfSlide(
  validation: NativeRoundtripAssertContext["validation"],
) {
  return validation.slides[0]?.animations?.flatMap((s) => s.effects) ?? [];
}

export const motionMechanismVerifications: Pick<
  ExhaustiveMechanismVerificationMap,
  MotionMechanismKey
> = {
  "motion-appear": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some((e) => e.preset === "appear"),
        `${stage} missing appear`,
      );
    },
  },
  "motion-fade": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some((e) => e.preset === "fade"),
        `${stage} missing fade`,
      );
    },
  },
  "motion-wipe": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some(
          (e) => e.preset === "wipe" && e.from === "right",
        ),
        `${stage} missing wipe`,
      );
    },
  },
  "motion-zoom": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some((e) => e.preset === "zoom"),
        `${stage} missing zoom`,
      );
    },
  },
  "motion-fly": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some(
          (e) => e.preset === "fly" && e.from === "bottom",
        ),
        `${stage} missing fly`,
      );
    },
  },
  "motion-float": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      const effects = allEffectsOfSlide(validation);
      assert.ok(effects.some((e) => e.preset === "floatUp"));
      assert.ok(effects.some((e) => e.preset === "floatDown"));
    },
  },
  "motion-spin-in": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some((e) => e.preset === "spinIn"),
      );
    },
  },
  "motion-stretch": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some((e) => e.preset === "stretch"),
      );
    },
  },
  "motion-spin": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some(
          (e) => e.preset === "spin" && e.by === 90,
        ),
      );
    },
  },
  "motion-breathe": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some(
          (e) => e.preset === "breathe" && e.repeatCount === 2,
        ),
      );
    },
  },
  "motion-fill-color": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some(
          (e) => e.preset === "fillColor" && e.toColor === "#10B981",
        ),
      );
    },
  },
  "motion-exit": {
    scenario: motionRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      assert.ok(
        allEffectsOfSlide(validation).some(
          (e) => e.kind === "exit" && e.preset === "fadeOut",
        ),
        `${stage} missing exit effect`,
      );
    },
  },
  "motion-choreography": {
    scenario: motionRoundtripScenario,
    async assertNative(context) {
      const { stage, validation } = context;
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      const s1 = validation.slides[0]!;
      assert.equal(s1.showMasterPlaceholderAnimations, true);
      assert.equal(s1.animations?.length, 3);
      assert.equal(s1.animations?.[0]?.trigger, "auto");
      assert.equal(s1.animations?.[1]?.trigger, "click");
      assert.equal(s1.animations?.[2]?.trigger, "click");
      const effects = allEffectsOfSlide(validation);
      assert.ok(effects.some((e) => e.startAfter !== undefined));
      assert.ok(effects.some((e) => e.by === "word" && e.intervalMs === 50));
      assert.ok(effects.some((e) => e.targetRange?.type === "paragraph"));
      assert.ok(effects.some((e) => e.targetRange?.type === "chart"));
      assert.equal(
        validation.masters?.[0]?.animations?.[0]?.effects[0]?.preset,
        "wipe",
      );
      assert.equal(
        validation.masters?.[0]?.layouts[0]?.animations?.[0]?.effects[0]
          ?.preset,
        "fade",
      );
      const masterOwnerEffects =
        validation.masters?.[0]?.animations?.flatMap((step) => step.effects) ??
        [];
      const layoutOwnerEffects =
        validation.masters?.[0]?.layouts[0]?.animations?.flatMap(
          (step) => step.effects,
        ) ?? [];
      for (const ownerEffects of [masterOwnerEffects, layoutOwnerEffects]) {
        assert.ok(
          ownerEffects.some(
            (effect) => effect.preset === "fade" && effect.repeatCount === 2,
          ),
          `${stage} missing repeated entrance owner motion`,
        );
        assert.ok(
          ownerEffects.some(
            (effect) =>
              effect.preset === "breathe" && effect.repeatCount === "forever",
          ),
          `${stage} missing repeated emphasis owner motion`,
        );
        assert.ok(
          ownerEffects.some(
            (effect) => effect.preset === "fadeOut" && effect.repeatCount === 2,
          ),
          `${stage} missing repeated exit owner motion`,
        );
      }
      assert.equal(
        validation.slides[0]?.objects.at(-1)?.name,
        validation.slides[1]?.objects[0]?.name,
      );
      await assertOwnerRangeImportFallback(context);
    },
  },
};
