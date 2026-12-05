import assert from "node:assert/strict";

import { paintPng } from "@officedk/pptxdk/node";
import { documentCapabilities } from "@pptxdk/core";
import { transitions } from "@pptxdk/core/capabilities/transition";
import { box, chart, deck, group, shape, slide } from "@pptxdk/core/document";
import {
  BuildError,
  createMorphScope,
  type CommonNode,
} from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { decodePng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { createElement, type ReactNode } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Box } from "../../../adapters.ts";
import { Chart } from "../../../adapters.ts";
import { Group } from "../../../adapters.ts";
import { Shape } from "../../../adapters.ts";
import { Deck, expandDocument, Slide } from "../../../adapters.ts";

function readPixel(
  pngBytes: Uint8Array,
  x: number,
  y: number,
): readonly [number, number, number, number] {
  const decoded = decodePng(pngBytes);
  const offset = (y * decoded.width + x) * 4;
  return [
    decoded.data[offset]!,
    decoded.data[offset + 1]!,
    decoded.data[offset + 2]!,
    decoded.data[offset + 3]!,
  ];
}

export const transitionPositiveScenario: CapabilityScenario = {
  id: "transition-and-morph-adjacent",
  capability: "transition",
  description:
    "Dual-author adjacent-slide transition and Morph scenario covering fade with p14 duration, advanceAfter, p159 morph pairing (moved/recolored/resized + entering), and p14 flip with fallback, while keeping static edit canvases unchanged.",
  visualCheckpoints: [
    "Page 1 (morph-origin): clean off-white canvas (#F8FAFC) with blue rectangle (#2563EB, dark navy border) on the left and dark slate circle (#0F172A) at center-left; fade transition and advanceAfter do not alter static pixels.",
    "Page 2 (morph-target): light slate canvas (#F1F5F9) with emerald rectangle (#059669) on the right, amber circle (#D97706) at bottom-left, and purple entering card (#7C3AED) at top-left; Morph declaration does not alter static edit canvas.",
    "Page 3 (flip-outro): dark navy canvas (#0F172A) with centered amber rectangle (#F59E0B); Flip transition does not alter static edit canvas.",
  ],
  nativeCheckpoints: [
    "Open candidate PPTX in PowerPoint/WPS and run Slide Show: Slide 1 fades in (500ms) and auto-advances after 2000ms.",
    "Verify Slide 1 -> Slide 2 performs Morph: the blue left rectangle smoothly moves/resizes/recolors into the emerald right rectangle, the dark circle morphs into the bottom-left amber circle, and the purple card fades/enters.",
    "Verify Slide 2 -> Slide 3 performs Flip (left) after 2500ms or click, and remains editable/saveable on reopen.",
  ],
  jsx() {
    const scope = createMorphScope();
    const hero = scope.handle("hero-panel");
    const badge = scope.handle("accent-dot");
    const entering = scope.handle("entering-card");

    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        {
          id: "morph-origin",
          background: "#F8FAFC",
          transition: transitions.fade({ duration: 500 }),
          advanceAfter: 2000,
        },
        createElement(Shape, {
          id: "hero-before",
          morphKey: hero,
          style: {
            position: "absolute",
            left: 60,
            top: 110,
            width: 140,
            height: 140,
            border: { color: "#1E3A8A", width: 2 },
            background: "#2563EB",
          },
        }),
        createElement(Shape, {
          id: "badge-before",
          morphKey: badge,
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 240,
            top: 150,
            width: 60,
            height: 60,
            background: "#0F172A",
          },
        }),
      ),
      createElement(
        Slide,
        {
          id: "morph-target",
          background: "#F1F5F9",
          transition: transitions.morph({
            duration: 1200,
            by: "object",
            fallback: transitions.fade(),
          }),
          advanceAfter: 2500,
        },
        createElement(Shape, {
          id: "hero-after",
          morphKey: hero,
          style: {
            position: "absolute",
            left: 360,
            top: 70,
            width: 220,
            height: 160,
            border: { color: "#064E3B", width: 2 },
            background: "#059669",
          },
        }),
        createElement(Shape, {
          id: "badge-after",
          morphKey: badge,
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 80,
            top: 210,
            width: 90,
            height: 90,
            background: "#D97706",
          },
        }),
        createElement(Shape, {
          id: "entering-card",
          morphKey: entering,
          style: {
            position: "absolute",
            left: 80,
            top: 50,
            width: 180,
            height: 80,
            background: "#7C3AED",
          },
        }),
      ),
      createElement(
        Slide,
        {
          id: "flip-outro",
          background: "#0F172A",
          transition: transitions.flip({
            direction: "left",
            fallback: transitions.push({ from: "right" }),
          }),
        },
        createElement(Shape, {
          id: "outro-card",
          style: {
            position: "absolute",
            left: 180,
            top: 110,
            width: 280,
            height: 140,
            background: "#F59E0B",
          },
        }),
      ),
    );
  },
  document() {
    const scope = createMorphScope();
    const hero = scope.handle("hero-panel");
    const badge = scope.handle("accent-dot");
    const entering = scope.handle("entering-card");

    return deck({ width: 640, height: 360 }).append(
      slide({
        id: "morph-origin",
        background: "#F8FAFC",
        transition: transitions.fade({ duration: 500 }),
        advanceAfter: 2000,
      }).append(
        shape({
          id: "hero-before",
          morphKey: hero,
          style: {
            position: "absolute",
            left: 60,
            top: 110,
            width: 140,
            height: 140,
            border: { color: "#1E3A8A", width: 2 },
            background: "#2563EB",
          },
        }),
        shape({
          id: "badge-before",
          morphKey: badge,
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 240,
            top: 150,
            width: 60,
            height: 60,
            background: "#0F172A",
          },
        }),
      ),
      slide({
        id: "morph-target",
        background: "#F1F5F9",
        transition: transitions.morph({
          duration: 1200,
          by: "object",
          fallback: transitions.fade(),
        }),
        advanceAfter: 2500,
      }).append(
        shape({
          id: "hero-after",
          morphKey: hero,
          style: {
            position: "absolute",
            left: 360,
            top: 70,
            width: 220,
            height: 160,
            border: { color: "#064E3B", width: 2 },
            background: "#059669",
          },
        }),
        shape({
          id: "badge-after",
          morphKey: badge,
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 80,
            top: 210,
            width: 90,
            height: 90,
            background: "#D97706",
          },
        }),
        shape({
          id: "entering-card",
          morphKey: entering,
          style: {
            position: "absolute",
            left: 80,
            top: 50,
            width: 180,
            height: 80,
            background: "#7C3AED",
          },
        }),
      ),
      slide({
        id: "flip-outro",
        background: "#0F172A",
        transition: transitions.flip({
          direction: "left",
          fallback: transitions.push({ from: "right" }),
        }),
      }).append(
        shape({
          id: "outro-card",
          style: {
            position: "absolute",
            left: 180,
            top: 110,
            width: 280,
            height: 140,
            background: "#F59E0B",
          },
        }),
      ),
    );
  },
  async assert({ author, resolution, pptx, preview }) {
    assert.equal(preview.pages.length, 3, author);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, [], `${author} p${page.page}`);
      assert.ok(page.svg?.includes("<svg"), `${author} p${page.page} svg`);
    }

    // Verify static canvas pixel colors match declared positions regardless of transition/advanceAfter.
    const pngResult = await paintPng(resolution);
    assert.deepEqual(
      readPixel(pngResult.pages[0]!.png!, 130, 180),
      [0x25, 0x63, 0xeb, 255],
      author,
    );
    assert.deepEqual(
      readPixel(pngResult.pages[0]!.png!, 270, 180),
      [0x0f, 0x17, 0x2a, 255],
      author,
    );
    assert.deepEqual(
      readPixel(pngResult.pages[1]!.png!, 470, 150),
      [0x05, 0x96, 0x69, 255],
      author,
    );
    assert.deepEqual(
      readPixel(pngResult.pages[1]!.png!, 125, 255),
      [0xd9, 0x77, 0x06, 255],
      author,
    );
    assert.deepEqual(
      readPixel(pngResult.pages[1]!.png!, 170, 90),
      [0x7c, 0x3a, 0xed, 255],
      author,
    );
    assert.deepEqual(
      readPixel(pngResult.pages[2]!.png!, 320, 180),
      [0xf5, 0x9e, 0x0b, 255],
      author,
    );

    const file = await validatePptx(pptx, {
      allowedExtensions: ["p14", "p159"],
    });
    assert.deepEqual(file.errors, [], author);
    assert.deepEqual(file.extensions, ["p14", "p159"], author);

    assert.equal(file.slides[0]?.advanceAfterMs, 2000, author);
    assert.deepEqual(
      file.slides[0]?.transition,
      {
        kind: "fade",
        speed: "fast",
        durationMs: 500,
        fallback: { kind: "fade", speed: "fast" },
      },
      author,
    );

    assert.equal(file.slides[1]?.advanceAfterMs, 2500, author);
    assert.deepEqual(
      file.slides[1]?.transition,
      {
        kind: "morph",
        speed: "slow",
        durationMs: 1200,
        by: "object",
        fallback: { kind: "fade", speed: "slow" },
      },
      author,
    );

    assert.deepEqual(
      file.slides[2]?.transition,
      {
        kind: "flip",
        speed: "slow",
        direction: "l",
        fallback: { kind: "push", speed: "slow", direction: "r" },
      },
      author,
    );

    // Verify paired !!morph names match across Slide 1 & Slide 2 and ordinary objects omit !!.
    assert.equal(
      file.slides[0]?.objects[0]?.name,
      file.slides[1]?.objects[0]?.name,
      author,
    );
    assert.match(file.slides[0]?.objects[0]?.name ?? "", /^!!/u, author);
    assert.equal(
      file.slides[0]?.objects[1]?.name,
      file.slides[1]?.objects[1]?.name,
      author,
    );
    assert.match(file.slides[0]?.objects[1]?.name ?? "", /^!!/u, author);
    assert.match(file.slides[1]?.objects[2]?.name ?? "", /^!!/u, author);
    assert.ok(
      !(file.slides[2]?.objects[0]?.name ?? "").startsWith("!!"),
      author,
    );

    // Baseline-only validation must reject the exported file because p14/p159 extensions are used.
    const baselineCheck = await validatePptx(pptx, {
      allowedExtensions: [],
    });
    assert.ok(
      baselineCheck.errors.some(({ code }) => code === "forbidden-extension"),
      author,
    );
  },
};

export const transitionBaselineVariantsScenario: CapabilityScenario = {
  id: "transition-baseline-strips-push-and-default-flip",
  capability: "transition",
  description:
    "Dual-author scenario covering top-level transitions.strips(), transitions.push(), and default rightward transitions.flip() while keeping static preview clean.",
  visualCheckpoints: [
    "Pages 1-3 render clean solid shapes with zero diagnostics regardless of strips, push, or default flip transitions.",
  ],
  nativeCheckpoints: [
    "Open exported PPTX and verify Slide 1 strips (rightDown), Slide 2 push (bottom), and Slide 3 flip (right).",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 320, height: 180 },
      createElement(
        Slide,
        {
          id: "strips-default",
          background: "#FFFFFF",
          transition: transitions.strips(),
        },
        createElement(Shape, {
          id: "s1-card",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "#2563EB",
          },
        }),
      ),
      createElement(
        Slide,
        {
          id: "push-default",
          background: "#FFFFFF",
          transition: transitions.push(),
        },
        createElement(Shape, {
          id: "s2-card",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "#059669",
          },
        }),
      ),
      createElement(
        Slide,
        {
          id: "flip-default-right",
          background: "#FFFFFF",
          transition: transitions.flip({
            fallback: transitions.strips({ direction: "leftUp" }),
          }),
        },
        createElement(Shape, {
          id: "s3-card",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "#D97706",
          },
        }),
      ),
    );
  },
  document() {
    return deck({ width: 320, height: 180 }).append(
      slide({
        id: "strips-default",
        background: "#FFFFFF",
        transition: transitions.strips(),
      }).append(
        shape({
          id: "s1-card",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "#2563EB",
          },
        }),
      ),
      slide({
        id: "push-default",
        background: "#FFFFFF",
        transition: transitions.push(),
      }).append(
        shape({
          id: "s2-card",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "#059669",
          },
        }),
      ),
      slide({
        id: "flip-default-right",
        background: "#FFFFFF",
        transition: transitions.flip({
          fallback: transitions.strips({ direction: "leftUp" }),
        }),
      }).append(
        shape({
          id: "s3-card",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 120,
            height: 80,
            background: "#D97706",
          },
        }),
      ),
    );
  },
  async assert({ author, pptx, preview }) {
    assert.equal(preview.pages.length, 3, author);
    const file = await validatePptx(pptx, { allowedExtensions: ["p14"] });
    assert.deepEqual(file.errors, [], author);
    assert.deepEqual(
      file.slides[0]?.transition,
      { kind: "strips", speed: "slow", direction: "rd" },
      author,
    );
    assert.deepEqual(
      file.slides[1]?.transition,
      { kind: "push", speed: "slow", direction: "d" },
      author,
    );
    assert.deepEqual(
      file.slides[2]?.transition,
      {
        kind: "flip",
        speed: "slow",
        direction: "r",
        fallback: { kind: "strips", speed: "slow", direction: "lu" },
      },
      author,
    );
  },
};

/**
 * Exercises every strips direction, push entry edge, and Morph granularity that affects written
 * output, complementing the baseline scenario without per-value transition tests.
 */
export const transitionValueVariantsScenario: CapabilityScenario = {
  id: "transition-strips-push-and-morph-value-variants",
  capability: "transition",
  description:
    "Dual-author scenario covering every strips direction, every push entry edge, and character-level Morph while keeping static preview clean.",
  visualCheckpoints: [
    "Pages 1-8 render clean solid shapes with zero diagnostics regardless of transition direction, entry edge, or Morph granularity.",
  ],
  nativeCheckpoints: [
    "Open exported PPTX and verify strips in all four diagonal directions, push from left/right/top, and Morph by character with a fade fallback.",
  ],
  jsx() {
    const cards = [
      ["strips-left-down", transitions.strips({ direction: "leftDown" })],
      ["strips-left-up", transitions.strips({ direction: "leftUp" })],
      ["strips-right-up", transitions.strips({ direction: "rightUp" })],
      ["strips-right", transitions.strips({ direction: "rightDown" })],
      ["push-left", transitions.push({ from: "left" })],
      ["push-right", transitions.push({ from: "right" })],
      ["push-top", transitions.push({ from: "top" })],
      [
        "morph-character",
        transitions.morph({
          by: "character",
          fallback: transitions.fade(),
        }),
      ],
    ] as const;
    return createElement(
      Deck,
      { width: 320, height: 180 },
      ...cards.map(([id, transition], index) =>
        createElement(
          Slide,
          { key: id, id, transition },
          createElement(Shape, {
            id: `${id}-card`,
            style: {
              position: "absolute",
              left: 40 + (index % 3) * 20,
              top: 40,
              width: 120,
              height: 80,
              background: "#2563EB",
            },
          }),
        ),
      ),
    );
  },
  document() {
    const cards = [
      ["strips-left-down", transitions.strips({ direction: "leftDown" })],
      ["strips-left-up", transitions.strips({ direction: "leftUp" })],
      ["strips-right-up", transitions.strips({ direction: "rightUp" })],
      ["strips-right", transitions.strips({ direction: "rightDown" })],
      ["push-left", transitions.push({ from: "left" })],
      ["push-right", transitions.push({ from: "right" })],
      ["push-top", transitions.push({ from: "top" })],
      [
        "morph-character",
        transitions.morph({
          by: "character",
          fallback: transitions.fade(),
        }),
      ],
    ] as const;
    return deck({ width: 320, height: 180 }).append(
      ...cards.map(([id, transition], index) =>
        slide({ id, transition }).append(
          shape({
            id: `${id}-card`,
            style: {
              position: "absolute",
              left: 40 + (index % 3) * 20,
              top: 40,
              width: 120,
              height: 80,
              background: "#2563EB",
            },
          }),
        ),
      ),
    );
  },
  assert({ author, pptx }) {
    return validatePptx(pptx, { allowedExtensions: ["p14", "p159"] }).then(
      (file) => {
        assert.deepEqual(file.errors, [], author);
        const expected = [
          { kind: "strips", speed: "slow", direction: "ld" },
          { kind: "strips", speed: "slow", direction: "lu" },
          { kind: "strips", speed: "slow", direction: "ru" },
          { kind: "strips", speed: "slow", direction: "rd" },
          { kind: "push", speed: "slow", direction: "l" },
          { kind: "push", speed: "slow", direction: "r" },
          { kind: "push", speed: "slow", direction: "u" },
          {
            kind: "morph",
            speed: "slow",
            by: "character",
            fallback: { kind: "fade", speed: "slow" },
          },
        ];
        assert.deepEqual(
          file.slides.map((slideItem) => slideItem.transition),
          expected,
          author,
        );
      },
    );
  },
};

type DualAuthorRejectionCase = {
  readonly id: string;
  readonly expectedCode: string;
  jsx(): ReactNode;
  document(): CommonNode;
};

const resolveDefault = createResolver(documentCapabilities);

export const transitionRejectionCases: readonly DualAuthorRejectionCase[] = [
  {
    id: "cross-object-morph-kind-mismatch-box-vs-chart",
    expectedCode: "invalid-continuity",
    jsx() {
      const key = createMorphScope().handle("panel");
      return createElement(
        Deck,
        {},
        createElement(
          Slide,
          { id: "src" },
          createElement(Box, {
            morphKey: key,
            style: { width: 120, height: 80, background: "#1D4ED8" },
          }),
        ),
        createElement(
          Slide,
          {
            id: "dst",
            transition: transitions.morph({ fallback: transitions.fade() }),
          },
          createElement(Chart, {
            morphKey: key,
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["A"] },
                series: [{ name: "S", values: [1] }],
              },
            ],
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 240,
              height: 140,
            },
          }),
        ),
      );
    },
    document() {
      const key = createMorphScope().handle("panel");
      return deck().append(
        slide({ id: "src" }).append(
          box({
            morphKey: key,
            style: { width: 120, height: 80, background: "#1D4ED8" },
          }),
        ),
        slide({
          id: "dst",
          transition: transitions.morph({ fallback: transitions.fade() }),
        }).append(
          chart({
            morphKey: key,
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["A"] },
                series: [{ name: "S", values: [1] }],
              },
            ],
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 240,
              height: 140,
            },
          }),
        ),
      );
    },
  },
  {
    id: "morph-inside-group-rejected",
    expectedCode: "invalid-continuity",
    jsx() {
      const key = createMorphScope().handle("member");
      return createElement(
        Deck,
        {},
        createElement(
          Slide,
          { id: "grouped" },
          createElement(
            Group,
            null,
            createElement(Shape, {
              morphKey: key,
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 60,
                height: 40,
              },
            }),
          ),
        ),
      );
    },
    document() {
      const key = createMorphScope().handle("member");
      return deck().append(
        slide({ id: "grouped" }).append(
          group().append(
            shape({
              morphKey: key,
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 60,
                height: 40,
              },
            }),
          ),
        ),
      );
    },
  },
];

/** Resolves dual-author negative transition and Morph cases without producing a PPTX. */
export async function runTransitionRejectionScenarios(): Promise<void> {
  for (const testCase of transitionRejectionCases) {
    for (const author of ["jsx", "document"] as const) {
      const document =
        author === "jsx"
          ? await expandDocument(testCase.jsx())
          : testCase.document();
      await assert.rejects(resolveDefault(document), (error: unknown) => {
        assert.ok(error instanceof BuildError, `${testCase.id} (${author})`);
        assert.ok(
          error.diagnostics.some((item) => item.code === testCase.expectedCode),
          `${testCase.id} (${author}): expected ${testCase.expectedCode}, got ${JSON.stringify(error.diagnostics)}`,
        );
        return true;
      });
    }
  }
}
