import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { resolve } from "@officedk/pptxdk";
import {
  after,
  appear,
  breathe,
  collapse,
  disappear,
  fade,
  fadeOut,
  fillColor,
  floatDown,
  floatOut,
  floatUp,
  fly,
  flyOut,
  motionSchedule,
  onStep,
  repeat,
  spin,
  spinIn,
  spinOut,
  stretch,
  wipe,
  wipeOut,
  zoom,
  zoomOut,
} from "@officedk/pptxdk";
import {
  createMotionScopeHandle,
  defineSlideLayout,
  font,
  type EmphasisEffect,
  type EntranceEffect,
  type ExitEffect,
} from "@officedk/pptxdk";
import {
  BuildError,
  createMorphScope,
  type BackgroundValue,
  type BorderValue,
  type CommonNode,
  type TextFillValue,
} from "@officedk/pptxdk";
import { paintPng } from "@officedk/pptxdk/node";
import {
  box,
  chart,
  deck,
  group,
  motionScope,
  paragraph,
  shape,
  slide,
  slideLayout,
  slideMaster,
  step,
  text,
  type MotionProps,
  type OwnerMotion,
} from "@officedk/pptxdk/vanilla";
import { createElement, type ComponentType, type ReactNode } from "react";

import { decodePng } from "../../../../helpers/png.ts";
import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Box } from "../../../adapters.ts";
import { Chart } from "../../../adapters.ts";
import { Group } from "../../../adapters.ts";
import { MotionScope, P, Step, useMotionScope } from "../../../adapters.ts";
import { Shape } from "../../../adapters.ts";
import { Text } from "../../../adapters.ts";
import {
  Deck,
  expandDocument,
  Slide,
  SlideLayout,
  SlideMaster,
} from "../../../adapters.ts";
import type { ResolvedMotion } from "./resolved-motion.ts";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

function pixelRgba(
  pngBytes: Uint8Array,
  x: number,
  y: number,
): readonly [number, number, number, number] {
  const decoded = decodePng(pngBytes);
  const px = Math.round(x);
  const py = Math.round(y);
  const offset = (py * decoded.width + px) * 4;
  return [
    decoded.data[offset]!,
    decoded.data[offset + 1]!,
    decoded.data[offset + 2]!,
    decoded.data[offset + 3]!,
  ];
}

export const motionPositiveScenario: CapabilityScenario = {
  id: "motion-choreography-and-static-canvas",
  capability: "motion",
  description:
    "Dual-author Motion scenario covering enter/emphasis effects, Step click groups, MotionScope sequence/stagger/after(cue) timing, container default entrance & motion={false} overrides, continuous breathe, static canvas visibility in PNGs, and real PPTX <p:timing> output.",
  visualCheckpoints: [
    "Page 1 (motion-choreography): light slate #F8FAFC canvas; all objects with enter animations remain statically visible on the edit canvas — blue #2563EB hero-badge at top-left, #EFF6FF bordered Text 'Step 1: Sequence Source' at top-center, emerald #10B981 follower-card at top-right, and in the second row amber #F59E0B, purple #8B5CF6, white bordered 'Step 2: Own Zoom', and muted #E2E8F0 box framing slate #64748B shape.",
    "Page 2 (motion-auto-and-continuous): white canvas; sky #0EA5E9 and teal #14B8A6 auto-staggered rectangles at top-left, #F1F5F9 blue-bordered 'Auto after stagger' text at top-right, and dark green #164E3D continuous breathe lamp at bottom-left all visible statically.",
  ],
  nativeCheckpoints: [
    "Open exported PPTX in PowerPoint/WPS slideshow: Page 1 starts blank for enter-animated objects, Click 1 sequences hero-badge (fade + 2x breathe) then hero-title (fly from left) followed 80ms later by follower-card (wipe + fillColor); Click 2 floats up amber and purple shapes together with own-entry zoom text while muted-box and muted-shape remain static.",
    "On Page 2, auto-a and auto-b stagger automatically on slide entry (100ms apart) followed 50ms later by auto-summary, while pulse-lamp breathes continuously until slide exit.",
  ],
  jsx() {
    function MotionDeck() {
      const source = useMotionScope();
      const follower = useMotionScope();
      const body = useMotionScope();
      const afterBody = useMotionScope();
      const lamp = useMotionScope();
      const ready = source.cue("ready");
      const bodyDone = body.cue("done");

      return createElement(
        Deck,
        { width: 640, height: 360 },
        createElement(
          Slide,
          { id: "motion-choreography", background: "#F8FAFC" },
          createElement(
            Step,
            { n: 1 },
            createElement(
              MotionScope,
              { scope: source, mode: "sequence", publishEnd: ready },
              createElement(Shape, {
                id: "hero-badge",
                enter: fade({ duration: 240 }),
                emphasis: repeat(
                  breathe({ period: 800, from: "#2563EB", to: "#60A5FA" }),
                  2,
                ),
                style: {
                  position: "absolute",
                  left: 32,
                  top: 36,
                  width: 120,
                  height: 68,
                  background: "#2563EB",
                },
              }),
              createElement(
                Text,
                {
                  id: "hero-title",
                  enter: fly({ from: "left", duration: 220 }),
                  style: {
                    position: "absolute",
                    left: 172,
                    top: 36,
                    width: 220,
                    height: 68,
                    fontFamily: jostFont,
                    fontSize: 16,
                    color: "#0F172A",
                    verticalAlign: "middle",
                    padding: 10,
                    background: "#EFF6FF",
                    border: { color: "#3B82F6", width: 2 },
                  },
                },
                "Step 1: Sequence Source",
              ),
            ),
            createElement(
              MotionScope,
              { scope: follower, startAt: after(ready, 80) },
              createElement(Shape, {
                id: "follower-card",
                enter: wipe({ from: "top", duration: 200 }),
                emphasis: fillColor({
                  from: "#10B981",
                  to: "#059669",
                  duration: 300,
                }),
                style: {
                  position: "absolute",
                  left: 412,
                  top: 36,
                  width: 196,
                  height: 68,
                  background: "#10B981",
                },
              }),
            ),
          ),
          createElement(
            Step,
            { n: 2 },
            createElement(
              Box,
              {
                id: "stagger-box",
                enter: floatUp({ duration: 180 }),
                style: {
                  position: "absolute",
                  left: 32,
                  top: 136,
                  width: 576,
                  display: "flex",
                  flexDirection: "row",
                  gap: 16,
                },
              },
              createElement(Shape, {
                id: "inherited-a",
                style: { width: 130, height: 76, background: "#F59E0B" },
              }),
              createElement(Shape, {
                id: "inherited-b",
                style: { width: 130, height: 76, background: "#8B5CF6" },
              }),
              createElement(
                Text,
                {
                  id: "own-entry-note",
                  enter: zoom({ duration: 160 }),
                  style: {
                    width: 170,
                    height: 76,
                    fontFamily: jostFont,
                    fontSize: 15,
                    color: "#0F172A",
                    verticalAlign: "middle",
                    padding: 10,
                    background: "#FFFFFF",
                    border: { color: "#CBD5E1", width: 1 },
                  },
                },
                "Step 2: Own Zoom",
              ),
              createElement(
                Box,
                {
                  id: "muted-box",
                  motion: false,
                  enter: fade(),
                  style: {
                    width: 98,
                    height: 76,
                    padding: 8,
                    background: "#E2E8F0",
                  },
                },
                createElement(Shape, {
                  id: "muted-shape",
                  enter: fade(),
                  style: { width: 82, height: 60, background: "#64748B" },
                }),
              ),
            ),
          ),
        ),
        createElement(
          Slide,
          { id: "motion-auto-and-continuous", background: "#FFFFFF" },
          createElement(
            MotionScope,
            {
              scope: body,
              mode: "stagger",
              each: 100,
              publishEnd: bodyDone,
            },
            createElement(Shape, {
              id: "auto-a",
              enter: fade({ duration: 200 }),
              style: {
                position: "absolute",
                left: 36,
                top: 44,
                width: 150,
                height: 80,
                background: "#0EA5E9",
              },
            }),
            createElement(Shape, {
              id: "auto-b",
              enter: fade({ duration: 200 }),
              style: {
                position: "absolute",
                left: 206,
                top: 44,
                width: 150,
                height: 80,
                background: "#14B8A6",
              },
            }),
          ),
          createElement(
            MotionScope,
            { scope: afterBody, startAt: after(bodyDone, 50) },
            createElement(
              Text,
              {
                id: "auto-summary",
                enter: wipe({ from: "left", duration: 180 }),
                style: {
                  position: "absolute",
                  left: 376,
                  top: 44,
                  width: 228,
                  height: 80,
                  fontFamily: jostFont,
                  fontSize: 16,
                  color: "#0F172A",
                  verticalAlign: "middle",
                  padding: 10,
                  background: "#F1F5F9",
                  border: { color: "#0284C7", width: 2 },
                },
              },
              "Auto after stagger",
            ),
          ),
          createElement(
            MotionScope,
            { scope: lamp },
            createElement(Shape, {
              id: "pulse-lamp",
              emphasis: repeat(
                breathe({ period: 1600, from: "#164E3D", to: "#4ADE80" }),
                "forever",
              ),
              style: {
                position: "absolute",
                left: 36,
                top: 160,
                width: 240,
                height: 80,
                background: "#164E3D",
              },
            }),
          ),
        ),
      );
    }

    return createElement(MotionDeck);
  },
  document() {
    const source = createMotionScopeHandle();
    const follower = createMotionScopeHandle();
    const body = createMotionScopeHandle();
    const afterBody = createMotionScopeHandle();
    const lamp = createMotionScopeHandle();
    const ready = source.cue("ready");
    const bodyDone = body.cue("done");

    return deck({ width: 640, height: 360 }).append(
      slide({ id: "motion-choreography", background: "#F8FAFC" }).append(
        step({ n: 1 }).append(
          motionScope(source, { mode: "sequence", publishEnd: ready }).append(
            shape({
              id: "hero-badge",
              enter: fade({ duration: 240 }),
              emphasis: repeat(
                breathe({ period: 800, from: "#2563EB", to: "#60A5FA" }),
                2,
              ),
              style: {
                position: "absolute",
                left: 32,
                top: 36,
                width: 120,
                height: 68,
                background: "#2563EB",
              },
            }),
            text("Step 1: Sequence Source", {
              id: "hero-title",
              enter: fly({ from: "left", duration: 220 }),
              style: {
                position: "absolute",
                left: 172,
                top: 36,
                width: 220,
                height: 68,
                fontFamily: jostFont,
                fontSize: 16,
                color: "#0F172A",
                verticalAlign: "middle",
                padding: 10,
                background: "#EFF6FF",
                border: { color: "#3B82F6", width: 2 },
              },
            }),
          ),
          motionScope(follower, { startAt: after(ready, 80) }).append(
            shape({
              id: "follower-card",
              enter: wipe({ from: "top", duration: 200 }),
              emphasis: fillColor({
                from: "#10B981",
                to: "#059669",
                duration: 300,
              }),
              style: {
                position: "absolute",
                left: 412,
                top: 36,
                width: 196,
                height: 68,
                background: "#10B981",
              },
            }),
          ),
        ),
        step({ n: 2 }).append(
          box({
            id: "stagger-box",
            enter: floatUp({ duration: 180 }),
            style: {
              position: "absolute",
              left: 32,
              top: 136,
              width: 576,
              display: "flex",
              flexDirection: "row",
              gap: 16,
            },
          }).append(
            shape({
              id: "inherited-a",
              style: { width: 130, height: 76, background: "#F59E0B" },
            }),
            shape({
              id: "inherited-b",
              style: { width: 130, height: 76, background: "#8B5CF6" },
            }),
            text("Step 2: Own Zoom", {
              id: "own-entry-note",
              enter: zoom({ duration: 160 }),
              style: {
                width: 170,
                height: 76,
                fontFamily: jostFont,
                fontSize: 15,
                color: "#0F172A",
                verticalAlign: "middle",
                padding: 10,
                background: "#FFFFFF",
                border: { color: "#CBD5E1", width: 1 },
              },
            }),
            box({
              id: "muted-box",
              motion: false,
              enter: fade(),
              style: {
                width: 98,
                height: 76,
                padding: 8,
                background: "#E2E8F0",
              },
            }).append(
              shape({
                id: "muted-shape",
                enter: fade(),
                style: { width: 82, height: 60, background: "#64748B" },
              }),
            ),
          ),
        ),
      ),
      slide({ id: "motion-auto-and-continuous", background: "#FFFFFF" }).append(
        motionScope(body, {
          mode: "stagger",
          each: 100,
          publishEnd: bodyDone,
        }).append(
          shape({
            id: "auto-a",
            enter: fade({ duration: 200 }),
            style: {
              position: "absolute",
              left: 36,
              top: 44,
              width: 150,
              height: 80,
              background: "#0EA5E9",
            },
          }),
          shape({
            id: "auto-b",
            enter: fade({ duration: 200 }),
            style: {
              position: "absolute",
              left: 206,
              top: 44,
              width: 150,
              height: 80,
              background: "#14B8A6",
            },
          }),
        ),
        motionScope(afterBody, { startAt: after(bodyDone, 50) }).append(
          text("Auto after stagger", {
            id: "auto-summary",
            enter: wipe({ from: "left", duration: 180 }),
            style: {
              position: "absolute",
              left: 376,
              top: 44,
              width: 228,
              height: 80,
              fontFamily: jostFont,
              fontSize: 16,
              color: "#0F172A",
              verticalAlign: "middle",
              padding: 10,
              background: "#F1F5F9",
              border: { color: "#0284C7", width: 2 },
            },
          }),
        ),
        motionScope(lamp).append(
          shape({
            id: "pulse-lamp",
            emphasis: repeat(
              breathe({ period: 1600, from: "#164E3D", to: "#4ADE80" }),
              "forever",
            ),
            style: {
              position: "absolute",
              left: 36,
              top: 160,
              width: 240,
              height: 80,
              background: "#164E3D",
            },
          }),
        ),
      ),
    );
  },
  async assert({ author, resolution, preview, validation }) {
    assert.deepEqual(validation.extensions, [], author);
    const p1 = preview.pages[0]!;
    const p2 = preview.pages[1]!;
    assert.deepEqual(p1.errors, [], author);
    assert.deepEqual(p2.errors, [], author);
    assert.ok(p1.svg?.includes("<svg"), author);
    assert.ok(p2.svg?.includes("<svg"), author);

    const pngResult = await paintPng(resolution);
    const png1 = pngResult.pages[0]!;
    const png2 = pngResult.pages[1]!;
    assert.ok(png1.png !== undefined, author);
    assert.ok(png2.png !== undefined, author);

    // Static edit canvas keeps enter-animated objects visibly rendered.
    assert.deepEqual(
      pixelRgba(png1.png, 92, 70),
      [0x25, 0x63, 0xeb, 255],
      author,
    );
    assert.deepEqual(
      pixelRgba(png1.png, 510, 70),
      [0x10, 0xb9, 0x81, 255],
      author,
    );
    assert.deepEqual(
      pixelRgba(png1.png, 97, 174),
      [0xf5, 0x9e, 0x0b, 255],
      author,
    );
    assert.deepEqual(
      pixelRgba(png1.png, 243, 174),
      [0x8b, 0x5c, 0xf6, 255],
      author,
    );
    assert.deepEqual(
      pixelRgba(png1.png, 559, 174),
      [0x64, 0x74, 0x8b, 255],
      author,
    );

    assert.deepEqual(
      pixelRgba(png2.png, 111, 84),
      [0x0e, 0xa5, 0xe9, 255],
      author,
    );
    assert.deepEqual(
      pixelRgba(png2.png, 281, 84),
      [0x14, 0xb8, 0xa6, 255],
      author,
    );
    assert.deepEqual(
      pixelRgba(png2.png, 156, 200),
      [0x16, 0x4e, 0x3d, 255],
      author,
    );

    const slide1 = resolution.report.slides[0]!;
    const slide2 = resolution.report.slides[1]!;
    const motion1 = slide1.capabilities?.["motion"] as ResolvedMotion;
    const motion2 = slide2.capabilities?.["motion"] as ResolvedMotion;
    assert.ok(motion1 !== undefined && motion2 !== undefined, author);

    assert.deepEqual(
      motion1.steps.map((s) => [
        s.trigger,
        s.number,
        s.effects.map((e) => [e.target.authorId, e.preset, e.startMs, e.endMs]),
      ]),
      [
        [
          "click",
          1,
          [
            ["hero-badge", "fade", 0, 240],
            ["hero-badge", "breathe", 240, 1840],
            ["hero-title", "fly", 1840, 2060],
            ["follower-card", "wipe", 2140, 2340],
            ["follower-card", "fillColor", 2340, 2640],
          ],
        ],
        [
          "click",
          2,
          [
            ["inherited-a", "floatUp", 0, 180],
            ["inherited-b", "floatUp", 0, 180],
            ["own-entry-note", "zoom", 0, 160],
          ],
        ],
      ],
      author,
    );

    const motionQuery1 = motionSchedule(slide1);
    assert.ok(motionQuery1 !== undefined, author);
    assert.equal(motionQuery1.steps.length, 2, author);
    assert.equal(motionQuery1.steps[0]?.cues[0]?.name, "ready", author);

    assert.equal(motion2.steps.length, 1, author);
    assert.equal(motion2.steps[0]?.trigger, "auto", author);
    assert.deepEqual(
      motion2.steps[0]?.effects.map((e) => [
        e.target.authorId,
        e.preset,
        e.startMs,
        e.endMs,
        e.completion,
      ]),
      [
        ["auto-a", "fade", 0, 200, undefined],
        ["pulse-lamp", "breathe", 0, undefined, "no-natural-completion"],
        ["auto-b", "fade", 100, 300, undefined],
        ["auto-summary", "wipe", 350, 530, undefined],
      ],
      author,
    );

    // Independent PPTX structure & target inspection.
    const fileSlide1 = validation.slides[0]!;
    const fileSlide2 = validation.slides[1]!;
    assert.equal(fileSlide1.animations?.length, 2, author);
    assert.deepEqual(
      fileSlide1.animations?.map((stepItem) => stepItem.trigger),
      ["click", "click"],
      author,
    );
    assert.equal(fileSlide2.animations?.[0]?.trigger, "auto", author);

    assert.ok(
      fileSlide2?.animations?.some((step) =>
        step.effects.some((effect) => effect.repeatCount === "forever"),
      ),
      author,
    );
  },
};

const variantChartGroups = [
  {
    kind: "column" as const,
    data: {
      kind: "shared-categories" as const,
      categories: ["A", "B"],
    },
    series: [{ name: "Series", values: [10, 20] }],
  },
];

type WholeTargetPreset =
  | {
      readonly name: string;
      readonly property: "enter";
      readonly effect: EntranceEffect;
    }
  | {
      readonly name: string;
      readonly property: "emphasis";
      readonly effect: EmphasisEffect;
    }
  | {
      readonly name: string;
      readonly property: "exit";
      readonly effect: ExitEffect;
    };

/**
 * Every effect preset that can target an object as a whole. Each preset is written on its own
 * object so the file-level assertion can prove that no untouched object splits into paragraph
 * ranges, paragraph builds, or additive position writes.
 */
const wholeTargetPresets: readonly WholeTargetPreset[] = [
  { name: "appear", property: "enter", effect: appear() },
  { name: "fade", property: "enter", effect: fade() },
  { name: "wipe", property: "enter", effect: wipe({ from: "left" }) },
  { name: "zoom", property: "enter", effect: zoom() },
  { name: "fly", property: "enter", effect: fly({ from: "top" }) },
  { name: "floatUp", property: "enter", effect: floatUp() },
  { name: "floatDown", property: "enter", effect: floatDown() },
  { name: "spinIn", property: "enter", effect: spinIn() },
  { name: "stretch", property: "enter", effect: stretch() },
  { name: "spin", property: "emphasis", effect: spin({ from: 225 }) },
  {
    name: "breathe",
    property: "emphasis",
    effect: breathe({ period: 1000, from: "#0070C0", to: "#FFFFFF" }),
  },
  {
    name: "fillColor",
    property: "emphasis",
    effect: fillColor({ from: "#0070C0", to: "#FFFFFF" }),
  },
  { name: "disappear", property: "exit", effect: disappear() },
  { name: "fadeOut", property: "exit", effect: fadeOut() },
  { name: "wipeOut", property: "exit", effect: wipeOut({ from: "left" }) },
  { name: "zoomOut", property: "exit", effect: zoomOut() },
  { name: "flyOut", property: "exit", effect: flyOut({ from: "top" }) },
  { name: "floatOut", property: "exit", effect: floatOut() },
  { name: "spinOut", property: "exit", effect: spinOut() },
  { name: "collapse", property: "exit", effect: collapse() },
];

function wholeTargetMotionProps(preset: WholeTargetPreset): MotionProps {
  switch (preset.property) {
    case "enter":
      return { enter: preset.effect };
    case "emphasis":
      return { emphasis: preset.effect };
    case "exit":
      return { exit: preset.effect };
  }
  const exhaustive: never = preset;
  throw new Error(`Unsupported whole target preset: ${String(exhaustive)}`);
}

type WholeTargetVariantStyle = {
  readonly color: TextFillValue;
  readonly background?: BackgroundValue;
  readonly border?: BorderValue;
};

type WholeTargetVariant = {
  readonly id: string;
  readonly kind: "text" | "shape";
  readonly filled: boolean;
  readonly padded: boolean;
  readonly style: WholeTargetVariantStyle;
};

type WholeTargetStyle = WholeTargetVariantStyle & {
  readonly position: "absolute";
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
  readonly fontFamily: typeof jostFont;
  readonly fontSize: number;
  readonly verticalAlign: "middle";
  readonly padding?: number;
};

// breathe/fillColor animate a native fill, so they only apply to filled shapes.
const wholeTargetVariants: readonly WholeTargetVariant[] = [
  {
    id: "whole-target-text",
    kind: "text",
    filled: false,
    padded: false,
    style: { color: "#0F172A" },
  },
  {
    id: "whole-target-text-fill",
    kind: "text",
    filled: true,
    padded: true,
    style: {
      color: "#0F172A",
      background: "#EFF6FF",
      border: { color: "#3B82F6", width: 1 },
    },
  },
  {
    id: "whole-target-filled-shape",
    kind: "shape",
    filled: true,
    padded: true,
    style: { color: "#FFFFFF", background: "#0070C0" },
  },
  {
    id: "whole-target-bordered-shape",
    kind: "shape",
    filled: false,
    padded: true,
    style: { color: "#0F172A", border: { color: "#0070C0", width: 1 } },
  },
];

function wholeTargetPresetsFor(
  variant: WholeTargetVariant,
): readonly WholeTargetPreset[] {
  return wholeTargetPresets.filter(({ name }) =>
    variant.kind === "shape" && variant.filled
      ? true
      : name !== "breathe" && name !== "fillColor",
  );
}

function wholeTargetBox(index: number): {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
} {
  return {
    left: 10 + (index % 5) * 124,
    top: 10 + Math.floor(index / 5) * 84,
    width: 118,
    height: 74,
  };
}

/** Slot style shared by both authoring entries so the files stay byte-identical. */
function wholeTargetObjectStyle(
  variant: WholeTargetVariant,
  index: number,
): WholeTargetStyle {
  return {
    position: "absolute",
    ...wholeTargetBox(index),
    fontFamily: jostFont,
    fontSize: 10,
    verticalAlign: "middle",
    ...(variant.padded ? { padding: 4 } : {}),
    ...variant.style,
  };
}

/**
 * Exercises every text/chart granularity, scope mode, moment point, exit preset, stepped effect,
 * and whole-text entrance array that affects written output, so schema value coverage is satisfied
 * by real scenario pages instead of per-value regression cases.
 */
const ownerMotionVariantLayout = defineSlideLayout({
  id: "motion-variants-blank-layout",
  name: "Motion Variants Blank Layout",
  type: "blank",
  preserve: true,
});

const ownerMotionVariantEffects: OwnerMotion = {
  steps: [
    {
      trigger: "auto",
      effects: [
        { target: { placeholder: "ftr" }, effect: appear() },
        { target: { placeholder: "ftr" }, effect: fade({ duration: 60 }) },
        {
          target: { placeholder: "ftr" },
          effect: wipe({ from: "top", duration: 60 }),
        },
        {
          target: { placeholder: "ftr" },
          effect: fly({ from: "right", duration: 60 }),
        },
        {
          target: { placeholder: "ftr" },
          effect: fly({ from: "bottom", duration: 60 }),
        },
        {
          target: { placeholder: "ftr" },
          effect: fly({ from: "left", duration: 60 }),
        },
        { target: { placeholder: "ftr" }, effect: floatUp({ duration: 60 }) },
        {
          target: { placeholder: "ftr" },
          effect: floatDown({ duration: 60 }),
        },
        { target: { placeholder: "ftr" }, effect: spinIn({ duration: 60 }) },
        { target: { placeholder: "ftr" }, effect: stretch({ duration: 60 }) },
        { target: { placeholder: "ftr" }, effect: zoom({ duration: 60 }) },
        {
          target: { placeholder: "ftr" },
          effect: spin({ by: 90, duration: 60 }),
        },
        {
          target: { placeholder: "ftr" },
          effect: fillColor({ from: "#2563EB", to: "#0F766E", duration: 60 }),
        },
        { target: { placeholder: "ftr" }, effect: disappear() },
        { target: { placeholder: "ftr" }, effect: fadeOut({ duration: 60 }) },
        {
          target: { placeholder: "ftr" },
          effect: wipeOut({ from: "bottom", duration: 60 }),
        },
        {
          target: { placeholder: "ftr" },
          effect: flyOut({ from: "top", duration: 60 }),
        },
        { target: { placeholder: "ftr" }, effect: floatOut({ duration: 60 }) },
        { target: { placeholder: "ftr" }, effect: spinOut({ duration: 60 }) },
        { target: { placeholder: "ftr" }, effect: zoomOut({ duration: 60 }) },
        { target: { placeholder: "ftr" }, effect: collapse({ duration: 60 }) },
      ],
    },
  ],
};

export const motionVariantsScenario: CapabilityScenario = {
  id: "motion-granularity-scope-and-exit-variants",
  capability: "motion",
  description:
    "Dual-author Motion variants covering every text and chart granularity, parallel scope mode, start/end/named moment starts, all exit presets, stepped effects, direct breathe emphasis, whole-text entrance arrays, every effect preset on whole-object Text and Shape targets with and without fill or border, and Group/Chart native collaboration.",
  visualCheckpoints: [
    "Pages 1-4 render every object statically with zero diagnostics; animations, exits, and scopes do not change the edit canvas.",
    "Pages 5-8 render every preset as a grid of small Text and Shape chips; fills and borders stay visible in the static canvas.",
  ],
  nativeCheckpoints: [
    "Initial and roundtrip PPTX retain category/series-element/category-element chart builds, letter text builds, parallel/sequence scopes, start/end/named starts, all exit presets, stepped routing, and whole-text single-object targets.",
    "Whole-object Text and Shape targets with and without fill or border stay one native target: no paragraph range, no paragraph build, and no additive position sum.",
  ],
  jsx() {
    function VariantsDeck() {
      const source = useMotionScope();
      const parallel = useMotionScope();
      const fromStart = useMotionScope();
      const fromEnd = useMotionScope();
      const fromCue = useMotionScope();
      const ready = source.cue("ready");
      return createElement(
        Deck,
        { width: 640, height: 360, style: { fontFamily: jostFont } },
        createElement(
          SlideMaster,
          {
            id: "motion-variants-master",
            name: "Motion Variants Master",
            preserve: true,
            placeholders: {
              ftr: {
                type: "ftr",
                style: {
                  position: "absolute",
                  left: 590,
                  top: 330,
                  width: 30,
                  height: 16,
                  background: "#2563EB",
                },
              },
            },
            motion: ownerMotionVariantEffects,
          },
          createElement(SlideLayout, { layout: ownerMotionVariantLayout }),
        ),
        createElement(
          Slide,
          { id: "motion-granularities", background: "#FFFFFF" },
          createElement(
            Text,
            {
              id: "letter-text",
              enter: fade({ by: "letter", intervalMs: 20, duration: 120 }),
              emphasis: spin({ by: "letter", intervalMs: 20, duration: 120 }),
              exit: fadeOut({ by: "letter", intervalMs: 20, duration: 120 }),
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 180,
                height: 40,
                fontFamily: jostFont,
                fontSize: 14,
              },
            },
            "Letters",
          ),
          createElement(
            Text,
            {
              id: "word-text",
              emphasis: spin({ by: "word", intervalMs: 20, duration: 120 }),
              exit: fadeOut({ by: "word", intervalMs: 20, duration: 120 }),
              style: {
                position: "absolute",
                left: 220,
                top: 20,
                width: 180,
                height: 40,
                fontFamily: jostFont,
                fontSize: 14,
              },
            },
            "Two words",
          ),
          createElement(
            Text,
            {
              id: "paragraph-text",
              emphasis: spin({ by: "paragraph", duration: 120 }),
              exit: fadeOut({ by: "paragraph", duration: 120 }),
              style: {
                position: "absolute",
                left: 420,
                top: 20,
                width: 180,
                height: 40,
                fontFamily: jostFont,
                fontSize: 14,
              },
            },
            "Paragraph",
          ),
          createElement(Chart, {
            id: "category-chart",
            enter: fade({ by: "category", duration: 120 }),
            emphasis: spin({ by: "category", duration: 120 }),
            exit: fadeOut({ by: "category", duration: 120 }),
            groups: variantChartGroups,
            style: {
              position: "absolute",
              left: 20,
              top: 80,
              width: 180,
              height: 240,
            },
          }),
          createElement(Chart, {
            id: "series-elements-chart",
            enter: wipe({ by: "seriesElements", duration: 120 }),
            emphasis: spin({ by: "seriesElements", duration: 120 }),
            exit: fadeOut({ by: "seriesElements", duration: 120 }),
            groups: variantChartGroups,
            style: {
              position: "absolute",
              left: 220,
              top: 80,
              width: 180,
              height: 240,
            },
          }),
          createElement(Chart, {
            id: "category-elements-chart",
            enter: zoom({ by: "categoryElements", duration: 120 }),
            emphasis: spin({ by: "categoryElements", duration: 120 }),
            exit: fadeOut({ by: "categoryElements", duration: 120 }),
            groups: variantChartGroups,
            style: {
              position: "absolute",
              left: 420,
              top: 80,
              width: 180,
              height: 240,
            },
          }),
        ),
        createElement(
          Slide,
          { id: "motion-scope-modes", background: "#FFFFFF" },
          createElement(
            MotionScope,
            { scope: source, mode: "sequence", publishEnd: ready },
            createElement(Shape, {
              id: "sequence-a",
              enter: fade({ duration: 100 }),
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 100,
                height: 50,
                background: "#2563EB",
              },
            }),
            createElement(Shape, {
              id: "sequence-b",
              enter: fade({ duration: 100 }),
              style: {
                position: "absolute",
                left: 140,
                top: 20,
                width: 100,
                height: 50,
                background: "#059669",
              },
            }),
          ),
          createElement(
            MotionScope,
            { scope: parallel, mode: "parallel" },
            createElement(Shape, {
              id: "parallel-a",
              enter: fade({ duration: 100 }),
              style: {
                position: "absolute",
                left: 20,
                top: 100,
                width: 100,
                height: 50,
                background: "#D97706",
              },
            }),
            createElement(Shape, {
              id: "parallel-b",
              enter: fade({ duration: 100 }),
              style: {
                position: "absolute",
                left: 140,
                top: 100,
                width: 100,
                height: 50,
                background: "#7C3AED",
              },
            }),
          ),
          createElement(
            MotionScope,
            { scope: fromStart, startAt: source.start },
            createElement(Shape, {
              id: "start-moment",
              enter: fade({ duration: 80 }),
              style: {
                position: "absolute",
                left: 280,
                top: 20,
                width: 100,
                height: 50,
                background: "#0EA5E9",
              },
            }),
          ),
          createElement(
            MotionScope,
            { scope: fromEnd, startAt: source.end },
            createElement(Shape, {
              id: "end-moment",
              enter: fade({ duration: 80 }),
              style: {
                position: "absolute",
                left: 280,
                top: 100,
                width: 100,
                height: 50,
                background: "#14B8A6",
              },
            }),
          ),
          createElement(
            MotionScope,
            { scope: fromCue, startAt: source.cue("ready") },
            createElement(Shape, {
              id: "named-moment",
              enter: fade({ duration: 80 }),
              style: {
                position: "absolute",
                left: 280,
                top: 180,
                width: 100,
                height: 50,
                background: "#F59E0B",
              },
            }),
          ),
        ),
        createElement(
          Slide,
          { id: "motion-exits-and-stepped", background: "#FFFFFF" },
          ...(
            [
              ["exit-disappear", disappear()],
              ["exit-fade", fadeOut({ duration: 80 })],
              ["exit-wipe", wipeOut({ from: "left", duration: 80 })],
              ["exit-fly", flyOut({ from: "right", duration: 80 })],
              ["exit-zoom", zoomOut({ duration: 80 })],
              ["exit-float", floatOut({ duration: 80 })],
              ["exit-spin", spinOut({ duration: 80 })],
              ["exit-collapse", collapse({ duration: 80 })],
            ] as const
          ).map(([id, exit], index) =>
            createElement(Shape, {
              key: id as string,
              id: id,
              enter: fade({ duration: 60 }),
              exit,
              style: {
                position: "absolute",
                left: 20 + (index % 4) * 110,
                top: 20 + Math.floor(index / 4) * 60,
                width: 90,
                height: 44,
                background: "#2563EB",
              },
            }),
          ),
          createElement(Shape, {
            id: "direct-breathe",
            emphasis: breathe({
              period: 400,
              from: "#164E3D",
              to: "#4ADE80",
            }),
            style: {
              position: "absolute",
              left: 470,
              top: 20,
              width: 100,
              height: 44,
              background: "#164E3D",
            },
          }),
          createElement(Shape, {
            id: "stepped-enter",
            enter: onStep(1, fade({ duration: 80 })),
            style: {
              position: "absolute",
              left: 470,
              top: 80,
              width: 100,
              height: 44,
              background: "#0F172A",
            },
          }),
          createElement(Shape, {
            id: "stepped-emphasis",
            emphasis: onStep(1, spin({ by: 45, duration: 300 })),
            style: {
              position: "absolute",
              left: 470,
              top: 140,
              width: 100,
              height: 44,
              background: "#9333EA",
            },
          }),
          createElement(Shape, {
            id: "stepped-exit",
            enter: fade({ duration: 60 }),
            exit: onStep(1, fadeOut({ duration: 80 })),
            style: {
              position: "absolute",
              left: 470,
              top: 200,
              width: 100,
              height: 44,
              background: "#DB2777",
            },
          }),
          createElement(Shape, {
            id: "array-stepped-wrappers",
            enter: [onStep(1, fade({ duration: 60 }))],
            emphasis: [onStep(1, repeat(spin({ by: 45, duration: 200 }), 2))],
            exit: [onStep(1, fadeOut({ duration: 60 }))],
            style: {
              position: "absolute",
              left: 470,
              top: 256,
              width: 100,
              height: 32,
              background: "#0284C7",
            },
          }),
          createElement(Shape, {
            id: "stepped-repeated-emphasis",
            emphasis: onStep(1, repeat(spin({ by: 45, duration: 200 }), 2)),
            style: {
              position: "absolute",
              left: 470,
              top: 296,
              width: 100,
              height: 32,
              background: "#0D9488",
            },
          }),
          createElement(
            Text,
            {
              id: "whole-text",
              enter: [
                appear(),
                fade({ duration: 60 }),
                wipe({ from: "top", duration: 60 }),
                zoom({ duration: 60 }),
                fly({ from: "left", duration: 60 }),
                floatUp({ duration: 60 }),
                floatDown({ duration: 60 }),
                spinIn({ duration: 60 }),
                stretch({ duration: 60 }),
              ],
              style: {
                position: "absolute",
                left: 20,
                top: 160,
                width: 400,
                height: 80,
                fontFamily: jostFont,
                fontSize: 14,
              },
            },
            createElement(P, null, "Whole object first"),
            createElement(P, null, "Whole object second"),
          ),
        ),
        createElement(
          Slide,
          { id: "motion-group-chart", background: "#FFFFFF" },
          createElement(
            Group,
            {
              id: "collab-group",
              emphasis: spin({ by: 90, duration: 400 }),
            },
            createElement(Shape, {
              id: "group-chip",
              enter: fade({ duration: 100 }),
              style: {
                position: "absolute",
                left: 32,
                top: 40,
                width: 90,
                height: 48,
                background: "#2563EB",
              },
            }),
          ),
          createElement(Chart, {
            id: "collab-chart",
            enter: fade({ by: "series", duration: 120 }),
            emphasis: spin({ by: "series", duration: 120 }),
            exit: fadeOut({ by: "series", duration: 120 }),
            groups: variantChartGroups,
            style: {
              position: "absolute",
              left: 180,
              top: 36,
              width: 420,
              height: 280,
            },
          }),
          createElement(
            Shape,
            {
              id: "whole-shape-text",
              enter: fade({ duration: 60 }),
              emphasis: spin({ by: 45, duration: 300 }),
              exit: fadeOut({ duration: 60 }),
              style: {
                position: "absolute",
                left: 32,
                top: 140,
                width: 120,
                height: 100,
                background: "#0EA5E9",
              },
            },
            createElement(P, null, "Shape first"),
            createElement(P, null, "Shape second"),
          ),
        ),
        ...wholeTargetVariants.map((variant) =>
          createElement(
            Slide,
            { key: variant.id, id: variant.id, background: "#FFFFFF" },
            ...wholeTargetPresetsFor(variant).map((preset, index) =>
              createElement(
                variant.kind === "text" ? Text : Shape,
                {
                  key: `${variant.id}-${preset.name}`,
                  id: `${variant.id}-${preset.name}`,
                  ...wholeTargetMotionProps(preset),
                  style: wholeTargetObjectStyle(variant, index),
                },
                createElement(P, { key: "first" }, "First"),
                createElement(P, { key: "second" }, "Second"),
              ),
            ),
          ),
        ),
      );
    }
    return createElement(VariantsDeck);
  },
  document() {
    const source = createMotionScopeHandle();
    const parallel = createMotionScopeHandle();
    const fromStart = createMotionScopeHandle();
    const fromEnd = createMotionScopeHandle();
    const fromCue = createMotionScopeHandle();
    const ready = source.cue("ready");
    return deck({
      width: 640,
      height: 360,
      style: { fontFamily: jostFont },
    }).append(
      slideMaster({
        id: "motion-variants-master",
        name: "Motion Variants Master",
        preserve: true,
        placeholders: {
          ftr: {
            type: "ftr",
            style: {
              position: "absolute",
              left: 590,
              top: 330,
              width: 30,
              height: 16,
              background: "#2563EB",
            },
          },
        },
        motion: ownerMotionVariantEffects,
      }).append(slideLayout(ownerMotionVariantLayout)),
      slide({ id: "motion-granularities", background: "#FFFFFF" }).append(
        text("Letters", {
          id: "letter-text",
          enter: fade({ by: "letter", intervalMs: 20, duration: 120 }),
          emphasis: spin({ by: "letter", intervalMs: 20, duration: 120 }),
          exit: fadeOut({ by: "letter", intervalMs: 20, duration: 120 }),
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 180,
            height: 40,
            fontFamily: jostFont,
            fontSize: 14,
          },
        }),
        text("Two words", {
          id: "word-text",
          emphasis: spin({ by: "word", intervalMs: 20, duration: 120 }),
          exit: fadeOut({ by: "word", intervalMs: 20, duration: 120 }),
          style: {
            position: "absolute",
            left: 220,
            top: 20,
            width: 180,
            height: 40,
            fontFamily: jostFont,
            fontSize: 14,
          },
        }),
        text("Paragraph", {
          id: "paragraph-text",
          emphasis: spin({ by: "paragraph", duration: 120 }),
          exit: fadeOut({ by: "paragraph", duration: 120 }),
          style: {
            position: "absolute",
            left: 420,
            top: 20,
            width: 180,
            height: 40,
            fontFamily: jostFont,
            fontSize: 14,
          },
        }),
        chart({
          id: "category-chart",
          enter: fade({ by: "category", duration: 120 }),
          emphasis: spin({ by: "category", duration: 120 }),
          exit: fadeOut({ by: "category", duration: 120 }),
          groups: variantChartGroups,
          style: {
            position: "absolute",
            left: 20,
            top: 80,
            width: 180,
            height: 240,
          },
        }),
        chart({
          id: "series-elements-chart",
          enter: wipe({ by: "seriesElements", duration: 120 }),
          emphasis: spin({ by: "seriesElements", duration: 120 }),
          exit: fadeOut({ by: "seriesElements", duration: 120 }),
          groups: variantChartGroups,
          style: {
            position: "absolute",
            left: 220,
            top: 80,
            width: 180,
            height: 240,
          },
        }),
        chart({
          id: "category-elements-chart",
          enter: zoom({ by: "categoryElements", duration: 120 }),
          emphasis: spin({ by: "categoryElements", duration: 120 }),
          exit: fadeOut({ by: "categoryElements", duration: 120 }),
          groups: variantChartGroups,
          style: {
            position: "absolute",
            left: 420,
            top: 80,
            width: 180,
            height: 240,
          },
        }),
      ),
      slide({ id: "motion-scope-modes", background: "#FFFFFF" }).append(
        motionScope(source, { mode: "sequence", publishEnd: ready }).append(
          shape({
            id: "sequence-a",
            enter: fade({ duration: 100 }),
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 100,
              height: 50,
              background: "#2563EB",
            },
          }),
          shape({
            id: "sequence-b",
            enter: fade({ duration: 100 }),
            style: {
              position: "absolute",
              left: 140,
              top: 20,
              width: 100,
              height: 50,
              background: "#059669",
            },
          }),
        ),
        motionScope(parallel, { mode: "parallel" }).append(
          shape({
            id: "parallel-a",
            enter: fade({ duration: 100 }),
            style: {
              position: "absolute",
              left: 20,
              top: 100,
              width: 100,
              height: 50,
              background: "#D97706",
            },
          }),
          shape({
            id: "parallel-b",
            enter: fade({ duration: 100 }),
            style: {
              position: "absolute",
              left: 140,
              top: 100,
              width: 100,
              height: 50,
              background: "#7C3AED",
            },
          }),
        ),
        motionScope(fromStart, { startAt: source.start }).append(
          shape({
            id: "start-moment",
            enter: fade({ duration: 80 }),
            style: {
              position: "absolute",
              left: 280,
              top: 20,
              width: 100,
              height: 50,
              background: "#0EA5E9",
            },
          }),
        ),
        motionScope(fromEnd, { startAt: source.end }).append(
          shape({
            id: "end-moment",
            enter: fade({ duration: 80 }),
            style: {
              position: "absolute",
              left: 280,
              top: 100,
              width: 100,
              height: 50,
              background: "#14B8A6",
            },
          }),
        ),
        motionScope(fromCue, { startAt: source.cue("ready") }).append(
          shape({
            id: "named-moment",
            enter: fade({ duration: 80 }),
            style: {
              position: "absolute",
              left: 280,
              top: 180,
              width: 100,
              height: 50,
              background: "#F59E0B",
            },
          }),
        ),
      ),
      slide({ id: "motion-exits-and-stepped", background: "#FFFFFF" }).append(
        ...(
          [
            ["exit-disappear", disappear()],
            ["exit-fade", fadeOut({ duration: 80 })],
            ["exit-wipe", wipeOut({ from: "left", duration: 80 })],
            ["exit-fly", flyOut({ from: "right", duration: 80 })],
            ["exit-zoom", zoomOut({ duration: 80 })],
            ["exit-float", floatOut({ duration: 80 })],
            ["exit-spin", spinOut({ duration: 80 })],
            ["exit-collapse", collapse({ duration: 80 })],
          ] as const
        ).map(([id, exit], index) =>
          shape({
            id: id,
            enter: fade({ duration: 60 }),
            exit,
            style: {
              position: "absolute",
              left: 20 + (index % 4) * 110,
              top: 20 + Math.floor(index / 4) * 60,
              width: 90,
              height: 44,
              background: "#2563EB",
            },
          }),
        ),
        shape({
          id: "direct-breathe",
          emphasis: breathe({
            period: 400,
            from: "#164E3D",
            to: "#4ADE80",
          }),
          style: {
            position: "absolute",
            left: 470,
            top: 20,
            width: 100,
            height: 44,
            background: "#164E3D",
          },
        }),
        shape({
          id: "stepped-enter",
          enter: onStep(1, fade({ duration: 80 })),
          style: {
            position: "absolute",
            left: 470,
            top: 80,
            width: 100,
            height: 44,
            background: "#0F172A",
          },
        }),
        shape({
          id: "stepped-emphasis",
          emphasis: onStep(1, spin({ by: 45, duration: 300 })),
          style: {
            position: "absolute",
            left: 470,
            top: 140,
            width: 100,
            height: 44,
            background: "#9333EA",
          },
        }),
        shape({
          id: "stepped-exit",
          enter: fade({ duration: 60 }),
          exit: onStep(1, fadeOut({ duration: 80 })),
          style: {
            position: "absolute",
            left: 470,
            top: 200,
            width: 100,
            height: 44,
            background: "#DB2777",
          },
        }),
        shape({
          id: "array-stepped-wrappers",
          enter: [onStep(1, fade({ duration: 60 }))],
          emphasis: [onStep(1, repeat(spin({ by: 45, duration: 200 }), 2))],
          exit: [onStep(1, fadeOut({ duration: 60 }))],
          style: {
            position: "absolute",
            left: 470,
            top: 256,
            width: 100,
            height: 32,
            background: "#0284C7",
          },
        }),
        shape({
          id: "stepped-repeated-emphasis",
          emphasis: onStep(1, repeat(spin({ by: 45, duration: 200 }), 2)),
          style: {
            position: "absolute",
            left: 470,
            top: 296,
            width: 100,
            height: 32,
            background: "#0D9488",
          },
        }),
        text(
          [paragraph("Whole object first"), paragraph("Whole object second")],
          {
            id: "whole-text",
            enter: [
              appear(),
              fade({ duration: 60 }),
              wipe({ from: "top", duration: 60 }),
              zoom({ duration: 60 }),
              fly({ from: "left", duration: 60 }),
              floatUp({ duration: 60 }),
              floatDown({ duration: 60 }),
              spinIn({ duration: 60 }),
              stretch({ duration: 60 }),
            ],
            style: {
              position: "absolute",
              left: 20,
              top: 160,
              width: 400,
              height: 80,
              fontFamily: jostFont,
              fontSize: 14,
            },
          },
        ),
      ),
      slide({ id: "motion-group-chart", background: "#FFFFFF" }).append(
        group({
          id: "collab-group",
          emphasis: spin({ by: 90, duration: 400 }),
        }).append(
          shape({
            id: "group-chip",
            enter: fade({ duration: 100 }),
            style: {
              position: "absolute",
              left: 32,
              top: 40,
              width: 90,
              height: 48,
              background: "#2563EB",
            },
          }),
        ),
        chart({
          id: "collab-chart",
          enter: fade({ by: "series", duration: 120 }),
          emphasis: spin({ by: "series", duration: 120 }),
          exit: fadeOut({ by: "series", duration: 120 }),
          groups: variantChartGroups,
          style: {
            position: "absolute",
            left: 180,
            top: 36,
            width: 420,
            height: 280,
          },
        }),
        shape([paragraph("Shape first"), paragraph("Shape second")], {
          id: "whole-shape-text",
          enter: fade({ duration: 60 }),
          emphasis: spin({ by: 45, duration: 300 }),
          exit: fadeOut({ duration: 60 }),
          style: {
            position: "absolute",
            left: 32,
            top: 140,
            width: 120,
            height: 100,
            background: "#0EA5E9",
          },
        }),
      ),
      ...wholeTargetVariants.map((variant) =>
        slide({ id: variant.id, background: "#FFFFFF" }).append(
          ...wholeTargetPresetsFor(variant).map((preset, index) => {
            const props = {
              id: `${variant.id}-${preset.name}`,
              ...wholeTargetMotionProps(preset),
              style: wholeTargetObjectStyle(variant, index),
            };
            return variant.kind === "text"
              ? text([paragraph("First"), paragraph("Second")], props)
              : shape([paragraph("First"), paragraph("Second")], props);
          }),
        ),
      ),
    );
  },
  assert({ author, resolution, validation }) {
    const motion = (page: number) =>
      resolution.report.slides[page]?.capabilities?.["motion"] as
        | ResolvedMotion
        | undefined;

    const granularity = new Map(
      motion(0)
        ?.steps.flatMap((step) => step.effects)
        .map((effect) => [effect.target.authorId, effect.by]),
    );
    assert.equal(granularity.get("letter-text"), "letter", author);
    assert.equal(granularity.get("category-chart"), "category", author);
    assert.equal(
      granularity.get("series-elements-chart"),
      "seriesElements",
      author,
    );
    assert.equal(
      granularity.get("category-elements-chart"),
      "categoryElements",
      author,
    );

    const nativeBuilds = new Set(
      validation.slides[0]?.animations
        ?.flatMap((step) => step.effects)
        .map((effect) => effect.nativeBuild),
    );
    for (const build of ["category", "seriesEl", "categoryEl"] as const) {
      assert.ok(
        nativeBuilds.has(build),
        `${author} missing chart build ${build}`,
      );
    }

    assert.ok(
      motion(1)?.scopes?.some((scope) => scope.mode === "parallel"),
      `${author} missing parallel scope`,
    );

    const exitPresets = new Set(
      motion(2)
        ?.steps.flatMap((step) => step.effects)
        .filter((effect) => effect.kind === "exit")
        .map((effect) => effect.preset),
    );
    for (const preset of [
      "disappear",
      "fadeOut",
      "wipeOut",
      "flyOut",
      "zoomOut",
      "floatOut",
      "spinOut",
      "collapse",
    ] as const) {
      assert.ok(exitPresets.has(preset), `${author} missing exit ${preset}`);
    }

    const wholeTextEffects =
      motion(2)
        ?.steps.flatMap((step) => step.effects)
        .filter((effect) => effect.target.authorId === "whole-text") ?? [];
    assert.equal(wholeTextEffects.length, 9, author);
    for (const effect of wholeTextEffects) {
      assert.equal(effect.target.range, undefined, author);
    }

    const collaboration = motion(3);
    assert.ok(collaboration !== undefined, author);
    assert.equal(collaboration.nativeProjections?.length, 1, author);
    assert.ok(
      (collaboration.nativeProjections?.[0]?.nativeEffects.length ?? 0) > 0,
      author,
    );
    assert.ok(
      collaboration.steps
        .flatMap((step) => step.effects)
        .some(
          (effect) =>
            effect.target.authorId === "collab-chart" && effect.by === "series",
        ),
      author,
    );
    const wholeShapeEffects =
      collaboration.steps
        .flatMap((step) => step.effects)
        .filter((effect) => effect.target.authorId === "whole-shape-text") ??
      [];
    assert.equal(wholeShapeEffects.length, 3, author);
    for (const effect of wholeShapeEffects) {
      assert.equal(effect.target.range, undefined, author);
    }

    // Whole-object targets must stay one native target on an unanimated-paragraph object:
    // no paragraph behavior ranges, no paragraph build, and no additive position sum.
    wholeTargetVariants.forEach((variant, offset) => {
      const page = 4 + offset;
      const slide = resolution.report.slides[page];
      const fileSlide = validation.slides[page];
      assert.ok(
        slide !== undefined && fileSlide !== undefined,
        `${author} ${variant.id} page`,
      );
      const targetIdByAuthor = new Map(
        slide.objects.flatMap((object) =>
          object.authorId === undefined
            ? []
            : [[object.authorId, object.id] as const],
        ),
      );
      const effects =
        fileSlide.animations?.flatMap((step) => step.effects) ?? [];
      const expected = wholeTargetPresetsFor(variant);
      assert.equal(
        effects.length,
        expected.length,
        `${author} ${variant.id} effect count`,
      );
      for (const { name } of expected) {
        const id = `${variant.id}-${name}`;
        const targetId = targetIdByAuthor.get(id);
        assert.ok(targetId !== undefined, `${author} ${id} target`);
        const effect = effects.find(
          (candidate) => candidate.targetId === targetId,
        );
        assert.ok(effect !== undefined, `${author} ${id} effect`);
        assert.equal(effect.preset, name, `${author} ${id} preset`);
        assert.equal(
          effect.targetRange,
          undefined,
          `${author} ${id} whole target range`,
        );
        assert.notEqual(
          effect.nativeBuild,
          "paragraph",
          `${author} ${id} paragraph build`,
        );
        for (const behavior of effect.nativeBehaviors ?? []) {
          assert.notEqual(
            behavior.targetRange?.type,
            "paragraph",
            `${author} ${id} behavior paragraph range`,
          );
          assert.notEqual(
            behavior.additive,
            "sum",
            `${author} ${id} additive sum`,
          );
        }
      }
    });
  },
};

export async function verifyMotionRejections(): Promise<void> {
  const resolveDefault = resolve;
  const resolveJsx = async (element: ReactNode) =>
    resolveDefault(await expandDocument(element));
  const resolveDocument = async (document: CommonNode) =>
    resolveDefault(document);
  const expectBuildError = async (
    label: string,
    run: () => Promise<unknown>,
    expectedCodes: readonly string[],
  ): Promise<void> => {
    await assert.rejects(run, (error: unknown) => {
      assert.ok(error instanceof BuildError, `${label}: expected BuildError`);
      assert.ok(
        error.diagnostics.some((d) => expectedCodes.includes(d.code)),
        `${label}: expected one of ${expectedCodes.join(", ")}, got ${JSON.stringify(error.diagnostics)}`,
      );
      return true;
    });
  };

  // Missing cue / missing scope
  const missingSource = createMotionScopeHandle();
  const missingFollower = createMotionScopeHandle();
  const missingCue = missingSource.cue("never-mounted");
  await expectBuildError(
    "jsx-missing-cue",
    () =>
      resolveJsx(
        createElement(
          Deck,
          { width: 320, height: 180 },
          createElement(
            Slide,
            { id: "missing" },
            createElement(
              MotionScope,
              { scope: missingFollower, startAt: after(missingCue, 20) },
              createElement(Shape, {
                id: "orphan",
                enter: fade(),
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 40,
                  height: 20,
                },
              }),
            ),
          ),
        ),
      ),
    ["broken-reference"],
  );
  await expectBuildError(
    "doc-missing-cue",
    () =>
      resolveDocument(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "missing" }).append(
            motionScope(missingFollower, {
              startAt: after(missingCue, 20),
            }).append(
              shape({
                id: "orphan",
                enter: fade(),
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 40,
                  height: 20,
                },
              }),
            ),
          ),
        ),
      ),
    ["broken-reference"],
  );

  // Cross-step cue dependency
  const crossA = createMotionScopeHandle();
  const crossB = createMotionScopeHandle();
  const crossCue = crossA.cue("done");
  await expectBuildError(
    "cross-step-cue",
    () =>
      resolveDocument(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "cross-step" }).append(
            step({ n: 1 }).append(
              motionScope(crossA, { publishEnd: crossCue }).append(
                shape({
                  id: "s1",
                  enter: fade(),
                  style: {
                    position: "absolute",
                    left: 10,
                    top: 10,
                    width: 40,
                    height: 20,
                  },
                }),
              ),
            ),
            step({ n: 2 }).append(
              motionScope(crossB, { startAt: after(crossCue, 10) }).append(
                shape({
                  id: "s2",
                  enter: fade(),
                  style: {
                    position: "absolute",
                    left: 10,
                    top: 40,
                    width: 40,
                    height: 20,
                  },
                }),
              ),
            ),
          ),
        ),
      ),
    ["invalid-structure"],
  );

  // Invalid breathe target on Group, fillColor on unfilled Shape, chart granularity on Shape, and repeated word iteration.
  await expectBuildError(
    "breathe-on-group",
    () =>
      resolveJsx(
        createElement(
          Deck,
          { width: 320, height: 180 },
          createElement(
            Slide,
            { id: "bad-breathe-group" },
            createElement(
              Group,
              {
                id: "g",
                emphasis: breathe({
                  period: 800,
                  from: "#164E3D",
                  to: "#4ADE80",
                }),
              },
              createElement(Shape, {
                id: "m",
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 40,
                  height: 20,
                  background: "#164E3D",
                },
              }),
            ),
          ),
        ),
      ),
    ["invalid-prop"],
  );
  await expectBuildError(
    "fillColor-unfilled-shape",
    () =>
      resolveDocument(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "bad-fill-color" }).append(
            shape({
              id: "hollow",
              emphasis: fillColor({
                from: "#10B981",
                to: "#059669",
                duration: 200,
              }),
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 40,
                height: 20,
              },
            }),
          ),
        ),
      ),
    ["invalid-prop"],
  );
  await expectBuildError(
    "chart-granularity-on-shape",
    () =>
      resolveDocument(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "bad-granularity" }).append(
            shape({
              id: "not-a-chart",
              enter: fade({ by: "series" }),
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 40,
                height: 20,
              },
            }),
          ),
        ),
      ),
    ["invalid-prop"],
  );
  await expectBuildError(
    "repeat-word-combination",
    () =>
      resolveDocument(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "bad-repeat" }).append(
            text("Hello world", {
              id: "t",
              enter: repeat(fade({ by: "word" }) as never, 2),
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 120,
                fontFamily: jostFont,
              },
            }),
          ),
        ),
      ),
    ["invalid-prop"],
  );

  // Transparent declarations validate their own props instead of reading unknown keys from core.
  const morphKey = createMorphScope().handle("step-key");
  await expectBuildError(
    "transparent-step-unknown-prop",
    () =>
      resolveJsx(
        createElement(
          Deck,
          null,
          createElement(
            Slide,
            { id: "transparent-own-validation" },
            createElement(
              Step as unknown as ComponentType<Record<string, unknown>>,
              { n: 1, morphKey },
              createElement(Shape, {
                style: {
                  position: "absolute",
                  left: 0,
                  top: 0,
                  width: 40,
                  height: 20,
                },
              }),
            ),
          ),
        ),
      ),
    ["unknown-prop"],
  );

  // Owner motion targets whole objects only; granular ranges previously wrote invalid chart or
  // paragraph targets, so they must fail as a typed build error during resolve.
  const rangedOwnerMotion = {
    steps: [
      {
        trigger: "auto",
        effects: [
          {
            target: { placeholder: "title" },
            effect: fade(),
            range: { type: "paragraph", start: 0, end: 0 },
          },
        ],
      },
    ],
  } as unknown as OwnerMotion;
  const rangedOwnerLayout = slideLayout({
    id: "ranged-owner-motion-layout",
    name: "Ranged owner motion layout",
    placeholders: {
      title: {
        type: "title",
        style: {
          position: "absolute",
          left: 10,
          top: 10,
          width: 200,
          height: 40,
        },
      },
    },
    motion: rangedOwnerMotion,
  });
  await expectBuildError(
    "owner-motion-range",
    () =>
      resolveDocument(
        deck({ width: 320, height: 180 }).append(
          slideMaster({ id: "ranged-owner-motion" }).append(rangedOwnerLayout),
        ),
      ),
    ["invalid-prop"],
  );
}
