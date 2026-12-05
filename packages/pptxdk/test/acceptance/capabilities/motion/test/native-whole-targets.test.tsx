import assert from "node:assert/strict";

import {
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
  spin,
  spinIn,
  spinOut,
  stretch,
  wipe,
  wipeOut,
  zoom,
  zoomOut,
} from "@pptxdk/core";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, unzipSync } from "fflate";
import { createElement } from "react";
import { describe, it } from "vitest";

import { Deck, Group, P, Shape, Slide, Text } from "../../../adapters.ts";
import { build } from "../../../test-helpers.ts";

const presets = [
  ["appear", appear(), "enter"],
  ["fade", fade(), "enter"],
  ["wipe", wipe({ from: "left" }), "enter"],
  ["zoom", zoom(), "enter"],
  ["fly", fly({ from: "top" }), "enter"],
  ["floatUp", floatUp(), "enter"],
  ["floatDown", floatDown(), "enter"],
  ["spinIn", spinIn(), "enter"],
  ["stretch", stretch(), "enter"],
  ["spin", spin({ from: 225 }), "emphasis"],
  [
    "breathe",
    breathe({ period: 1000, from: "#0070C0", to: "#FFFFFF" }),
    "emphasis",
  ],
  ["fillColor", fillColor({ from: "#0070C0", to: "#FFFFFF" }), "emphasis"],
  ["disappear", disappear(), "exit"],
  ["fadeOut", fadeOut(), "exit"],
  ["wipeOut", wipeOut({ from: "left" }), "exit"],
  ["zoomOut", zoomOut(), "exit"],
  ["flyOut", flyOut({ from: "top" }), "exit"],
  ["floatOut", floatOut(), "exit"],
  ["spinOut", spinOut(), "exit"],
  ["collapse", collapse(), "exit"],
] as const;

const paragraphs = [
  createElement(P, { key: "first" }, "First paragraph"),
  createElement(P, { key: "second" }, "Second paragraph"),
];

function slideXml(pptx: Uint8Array, path = "ppt/slides/slide1.xml"): string {
  const part = unzipSync(pptx)[path];
  assert.ok(part !== undefined, `${path} must exist`);
  return strFromU8(part);
}

function positionBehaviors(xml: string): readonly string[] {
  return [...xml.matchAll(/<p:anim\b[\s\S]*?<\/p:anim>/gu)]
    .map(([behavior]) => behavior ?? "")
    .filter(
      (behavior) =>
        behavior.includes("<p:attrName>ppt_x</p:attrName>") ||
        behavior.includes("<p:attrName>ppt_y</p:attrName>"),
    );
}

describe("native whole-object animation targets", () => {
  it("targets a standalone text box as one object for every preset without paragraph-level effects", async () => {
    // breathe and fillColor animate a native fill, so they only apply to shapes.
    const textPresets = presets.filter(
      ([preset]) => preset !== "breathe" && preset !== "fillColor",
    );
    for (const [preset, effect, property] of textPresets) {
      const result = await build(
        createElement(
          Deck,
          { width: 320, height: 180 },
          createElement(
            Slide,
            { id: `whole-${preset}` },
            createElement(
              Text,
              {
                id: `${preset}-text`,
                [property]: effect,
                style: {
                  position: "absolute",
                  left: 40,
                  top: 40,
                  width: 200,
                  height: 80,
                },
              },
              ...paragraphs,
            ),
          ),
        ),
      );
      const target = result.report.slides[0]?.objects[0]?.id;
      assert.ok(target !== undefined, preset);
      const xml = slideXml(result.pptx);
      assert.ok(
        xml.includes(`<p:spTgt spid="${target}"></p:spTgt>`),
        `${preset} must target the whole text box`,
      );
      assert.ok(!xml.includes("<p:txEl>"), `${preset} must not split text`);
      assert.ok(
        !xml.includes("<p:bg>"),
        `${preset} must not add a background branch`,
      );
      assert.ok(
        !xml.includes('grpId="1"'),
        `${preset} must not build by paragraph`,
      );
      assert.ok(
        !/<p:bldP\b[^>]*\bbuild="p"/u.test(xml),
        `${preset} must not declare a paragraph build`,
      );
      for (const behavior of positionBehaviors(xml)) {
        assert.ok(
          !behavior.includes('additive="sum"'),
          `${preset} must not sum position onto the canvas origin`,
        );
      }
      const file = await validatePptx(result.pptx);
      assert.deepEqual(file.errors, [], preset);
    }
  });

  it("targets a filled text shape as one object for every preset without paragraph-level effects", async () => {
    for (const [preset, effect, property] of presets) {
      const result = await build(
        createElement(
          Deck,
          { width: 320, height: 180 },
          createElement(
            Slide,
            { id: `shape-${preset}` },
            createElement(
              Shape,
              {
                id: `${preset}-shape`,
                [property]: effect,
                style: {
                  position: "absolute",
                  left: 40,
                  top: 40,
                  width: 200,
                  height: 80,
                  background: "#0070C0",
                  fontSize: 16,
                  color: "#FFFFFF",
                },
              },
              ...paragraphs,
            ),
          ),
        ),
      );
      const target = result.report.slides[0]?.objects[0]?.id;
      assert.ok(target !== undefined, preset);
      const xml = slideXml(result.pptx);
      assert.ok(
        xml.includes(`<p:spTgt spid="${target}"></p:spTgt>`),
        `${preset} must target the whole shape`,
      );
      assert.ok(!xml.includes("<p:txEl>"), `${preset} must not split text`);
      assert.ok(
        !xml.includes("<p:bg>"),
        `${preset} must not add a background branch`,
      );
      assert.ok(
        !xml.includes('grpId="1"'),
        `${preset} must not build by paragraph`,
      );
      for (const behavior of positionBehaviors(xml)) {
        assert.ok(
          !behavior.includes('additive="sum"'),
          `${preset} must not sum position onto the canvas origin`,
        );
      }
      const file = await validatePptx(result.pptx);
      assert.deepEqual(file.errors, [], preset);
    }
  });
});

const mixedTextCases = [
  ["appear", appear(), "enter"],
  ["fade", fade(), "enter"],
  ["wipe", wipe({ from: "left" }), "enter"],
  ["zoom", zoom(), "enter"],
  ["fly", fly({ from: "left" }), "enter"],
  ["floatUp", floatUp(), "enter"],
  ["floatDown", floatDown(), "enter"],
  ["spinIn", spinIn(), "enter"],
  ["stretch", stretch(), "enter"],
  ["spin", spin({ from: 225 }), "emphasis"],
  ["disappear", disappear(), "exit"],
  ["fadeOut", fadeOut(), "exit"],
  ["wipeOut", wipeOut({ from: "left" }), "exit"],
  ["zoomOut", zoomOut(), "exit"],
  ["flyOut", flyOut({ from: "top" }), "exit"],
  ["floatOut", floatOut(), "exit"],
  ["spinOut", spinOut(), "exit"],
  ["collapse", collapse(), "exit"],
] as const;

const mixedShapeCases = [
  ["zoom", zoom()],
  ["fly", fly({ from: "left" })],
  ["floatUp", floatUp()],
  ["floatDown", floatDown()],
  ["spinIn", spinIn()],
  ["stretch", stretch()],
] as const;

describe("mixed paragraph-level animation projections", () => {
  it("keeps paragraph builds but writes complete position formulas for text mixing paragraph effects", async () => {
    for (const [preset, effect, property] of mixedTextCases) {
      const paragraphEffect = fade({ by: "paragraph", duration: 300 });
      const result = await build(
        createElement(
          Deck,
          { width: 320, height: 180 },
          createElement(
            Slide,
            { id: "mixed-" + preset },
            createElement(
              Text,
              {
                id: preset + "-mixed-text",
                ...(property === "enter"
                  ? { enter: [effect, paragraphEffect] }
                  : { enter: paragraphEffect, [property]: effect }),
                style: {
                  position: "absolute",
                  left: 40,
                  top: 40,
                  width: 200,
                  height: 80,
                },
              },
              ...paragraphs,
            ),
          ),
        ),
      );
      const xml = slideXml(result.pptx);
      assert.ok(
        xml.includes("<p:txEl>"),
        preset + " must keep paragraph targets while mixing",
      );
      for (const behavior of positionBehaviors(xml)) {
        assert.ok(
          !behavior.includes('additive="sum"'),
          preset + " must not sum position onto the canvas origin",
        );
      }
      const file = await validatePptx(result.pptx);
      assert.deepEqual(file.errors, [], preset);
    }
  });

  it("writes complete position formulas for shape companions of mixed whole entrances", async () => {
    for (const [preset, effect] of mixedShapeCases) {
      const result = await build(
        createElement(
          Deck,
          { width: 320, height: 180 },
          createElement(
            Slide,
            { id: "companion-" + preset },
            createElement(
              Shape,
              {
                id: preset + "-companion-shape",
                enter: [effect, fade({ by: "paragraph", duration: 300 })],
                style: {
                  position: "absolute",
                  left: 40,
                  top: 40,
                  width: 200,
                  height: 80,
                  background: "#0070C0",
                  fontSize: 16,
                  color: "#FFFFFF",
                },
              },
              ...paragraphs,
            ),
          ),
        ),
      );
      const xml = slideXml(result.pptx);
      assert.ok(
        xml.includes("<p:txEl>"),
        preset + " must keep paragraph companions",
      );
      for (const behavior of positionBehaviors(xml)) {
        assert.ok(
          !behavior.includes('additive="sum"'),
          preset + " must not sum position onto the canvas origin",
        );
      }
      const file = await validatePptx(result.pptx);
      assert.deepEqual(file.errors, [], preset);
    }
  });

  it("writes complete position formulas for native group rotation projections", async () => {
    const result = await build(
      createElement(
        Deck,
        { width: 960, height: 540 },
        createElement(
          Slide,
          { id: "group-spin" },
          createElement(
            Group,
            {
              id: "spin-group",
              name: "spin-group",
              emphasis: spin({ duration: 4000, from: 225 }),
            },
            createElement(Text, {
              id: "spin-text-member",
              enter: fade({ duration: 4000 }),
              children: [
                createElement(P, { key: "long" }, "A long member paragraph"),
                createElement(P, { key: "short" }, "SHORT"),
              ],
              style: {
                position: "absolute",
                left: 110,
                top: 130,
                width: 260,
                height: 120,
                background: "#DBEAFE",
              },
            }),
            createElement(Shape, {
              id: "spin-shape-member",
              name: "spin-shape-member",
              style: {
                position: "absolute",
                left: 470,
                top: 230,
                width: 64,
                height: 64,
                background: "#F97316",
              },
            }),
          ),
        ),
      ),
    );
    const xml = slideXml(result.pptx);
    const positions = positionBehaviors(xml);
    assert.ok(positions.length > 0, "group rotation must project positions");
    for (const behavior of positions) {
      assert.ok(
        !behavior.includes('additive="sum"'),
        "group rotation must not sum position onto the canvas origin",
      );
    }
    const file = await validatePptx(result.pptx);
    assert.deepEqual(file.errors, []);
  });
});
