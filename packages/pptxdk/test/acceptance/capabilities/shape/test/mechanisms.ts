import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { importPptx, preset } from "@officedk/pptxdk";
import {
  linearGradient,
  radialGradient,
  type CustomGeometry,
} from "@officedk/pptxdk";
import { font } from "@officedk/pptxdk";
import { CommonNode } from "@officedk/pptxdk";
import { paintPng } from "@officedk/pptxdk/node";
import {
  box,
  deck,
  group,
  line,
  shape,
  slide,
  text,
} from "@officedk/pptxdk/vanilla";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import { decodePng, encodePng } from "../../../../helpers/png.ts";
import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Box } from "../../../adapters.ts";
import { Group } from "../../../adapters.ts";
import { Line } from "../../../adapters.ts";
import { Shape } from "../../../adapters.ts";
import { Text } from "../../../adapters.ts";
import { Deck, Slide } from "../../../adapters.ts";
import type { ExhaustiveMechanismVerificationMap } from "../../../mechanism-verification.ts";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const sampleFillPng = (() => {
  const img = { width: 4, height: 4, data: new Uint8Array(4 * 4 * 4) };
  for (let i = 0; i < img.data.length; i += 4) {
    img.data.set([0x16, 0xa3, 0x4a, 255], i);
  }
  return encodePng(img);
})();

export const customBezierShape: CustomGeometry = {
  type: "custom",
  width: 100,
  height: 100,
  paths: [
    {
      commands: [
        { op: "M", x: 10, y: 80 },
        { op: "C", x1: 10, y1: 15, x2: 90, y2: 15, x: 90, y: 80 },
        { op: "Q", x1: 50, y1: 95, x: 10, y: 80 },
        { op: "Z" },
      ],
      fill: true,
      stroke: true,
    },
  ],
};

function findFirstSlideNode(root: CommonNode): CommonNode | undefined {
  if (root.type === "slide") return root;
  for (const child of root.children) {
    if (child instanceof CommonNode) {
      const found = findFirstSlideNode(child);
      if (found !== undefined) return found;
    }
  }
  return undefined;
}

function findShapeNodeByName(
  root: CommonNode,
  name: string,
): CommonNode | undefined {
  let matched: CommonNode | undefined;
  const visit = (node: CommonNode): void => {
    if (matched !== undefined) return;
    if (node.type === "shape" && node.props["name"] === name) {
      matched = node;
      return;
    }
    for (const child of node.children) {
      if (child instanceof CommonNode) {
        visit(child);
      }
    }
  };
  visit(root);
  return matched;
}

function extractShapeXmlByName(slideXml: string, name: string): string {
  const marker = `name="${name}"`;
  const markerIdx = slideXml.indexOf(marker);
  assert.ok(markerIdx >= 0, `Expected <p:sp> with ${marker} in slide XML`);
  const spStart = slideXml.lastIndexOf("<p:sp>", markerIdx);
  const spEnd = slideXml.indexOf("</p:sp>", markerIdx);
  assert.ok(
    spStart >= 0 && spEnd > spStart,
    `Expected enclosing <p:sp>...</p:sp> for ${marker}`,
  );
  return slideXml.slice(spStart, spEnd + "</p:sp>".length);
}

export const shapeAndGroupRoundtripScenario: CapabilityScenario = {
  id: "mechanism-shape-group-layout-roundtrip",
  capability: "shape",
  description:
    "Minimal dual-author Transitional scenario covering preset shapes, custom geometry, solid/gradient/image fills, lines/arrows, shadows, transforms, z-order, recursive groups, and expanded Box/Flex layout reconstruction.",
  visualCheckpoints: [
    "Page 1: rounded solid shape with shadow & dashed border, linear-gradient ellipse with softEdge, image-filled rect, arrow line, radial-gradient custom bezier shape, and z-ordered overlap.",
    "Page 2: rotated outer Group with Hexagon shape and nested rotated inner Group, plus Flex Box with visible rounded card containing a badge shape.",
    "Page 3: shape with embedded-font text and Group containing a labeled shape and Text member.",
  ],
  nativeCheckpoints: [
    "Initial and roundtrip PPTX retain preset/custom geometry, fills, arrow line ends, z-order, recursive <p:grpSp> members, shape/group text, and expanded layout shapes.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "shapes-and-fills" },
        createElement(Shape, {
          id: "preset-solid",
          name: "Preset Solid",
          geometry: "roundRect",
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 140,
            height: 72,
            background: "#2563EB",
            border: { color: "#1E293B", width: 3, style: "dashed" },
            rotate: 15,
            boxShadow: {
              color: { color: "#000000", alpha: 0.35 },
              blur: 4,
              distance: 4,
              angle: 90,
            },
            zIndex: 1,
          },
        }),
        createElement(Shape, {
          id: "preset-linear-grad",
          name: "Preset Linear",
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 190,
            top: 24,
            width: 130,
            height: 76,
            background: linearGradient(135, "#1D4ED8", "#0EA5E9"),
            opacity: 0.8,
            softEdge: 4,
            zIndex: 2,
          },
        }),
        createElement(Shape, {
          id: "preset-image-fill",
          name: "Preset ImageFill",
          geometry: "rect",
          style: {
            position: "absolute",
            left: 344,
            top: 24,
            width: 120,
            height: 76,
            background: { image: sampleFillPng },
            border: { color: "#0F172A", width: 2 },
          },
        }),
        createElement(Line, {
          id: "arrow-connector",
          name: "Arrow Connector",
          stroke: {
            color: "#DC2626",
            width: 2,
            startArrow: "oval",
            endArrow: "triangle",
          },
          style: {
            position: "absolute",
            left: 488,
            top: 56,
            width: 120,
            height: 2,
            flipH: true,
          },
        }),
        createElement(Shape, {
          id: "custom-radial",
          name: "Custom Radial",
          geometry: customBezierShape,
          style: {
            position: "absolute",
            left: 24,
            top: 140,
            width: 140,
            height: 100,
            flipV: true,
            background: radialGradient("#FEF3C7", "#D97706"),
            border: { color: "#78350F", width: 2 },
          },
        }),
        createElement(Shape, {
          id: "front-amber",
          name: "Front Amber",
          style: {
            position: "absolute",
            left: 220,
            top: 150,
            width: 100,
            height: 70,
            background: "#F59E0B",
            zIndex: 5,
          },
        }),
        createElement(Shape, {
          id: "back-slate",
          name: "Back Slate",
          style: {
            position: "absolute",
            left: 260,
            top: 180,
            width: 100,
            height: 70,
            background: "#334155",
            zIndex: 1,
          },
        }),
      ),
      createElement(
        Slide,
        { id: "groups-and-layout" },
        createElement(
          Group,
          { id: "outer-group", name: "Outer Cluster", style: { rotate: 12 } },
          createElement(Shape, {
            id: "member-shape",
            name: "Member Shape",
            geometry: "hexagon",
            style: {
              position: "absolute",
              left: 32,
              top: 36,
              width: 110,
              height: 64,
              background: "#10B981",
            },
          }),
          createElement(
            Group,
            {
              id: "inner-group",
              name: "Inner Cluster",
              style: { rotate: -18 },
            },
            createElement(Shape, {
              id: "nested-leaf",
              name: "Nested Leaf",
              geometry: "diamond",
              style: {
                position: "absolute",
                left: 80,
                top: 124,
                width: 90,
                height: 64,
                background: "#EC4899",
                flipH: true,
              },
            }),
          ),
        ),
        createElement(
          Box,
          {
            id: "transparent-flex",
            style: {
              position: "absolute",
              left: 340,
              top: 36,
              width: 260,
              display: "flex",
              flexDirection: "column",
              gap: 12,
            },
          },
          createElement(
            Box,
            {
              id: "visible-card",
              style: {
                padding: 12,
                display: "flex",
                flexDirection: "row",
                gap: 10,
                background: "#EFF6FF",
                border: { color: "#2563EB", width: 2 },
                borderRadius: 10,
              },
            },
            createElement(Shape, {
              id: "boxed-badge",
              name: "Boxed Badge",
              style: { width: 48, height: 24, background: "#1D4ED8" },
            }),
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "shape-and-group-text" },
        createElement(
          Shape,
          {
            id: "text-shape",
            name: "Preset Text",
            geometry: "roundRect",
            style: {
              position: "absolute",
              left: 24,
              top: 28,
              width: 160,
              height: 64,
              background: "#1E40AF",
              fontFamily: jostFont,
              fontSize: 14,
              color: "#FFFFFF",
              align: "center",
              verticalAlign: "middle",
            },
          },
          "Solid",
        ),
        createElement(
          Group,
          { id: "text-group", name: "Text Cluster" },
          createElement(
            Shape,
            {
              id: "labeled-hex",
              name: "Labeled Hex",
              geometry: "hexagon",
              style: {
                position: "absolute",
                left: 24,
                top: 120,
                width: 110,
                height: 64,
                background: "#10B981",
                fontFamily: jostFont,
                fontSize: 13,
                color: "#FFFFFF",
                align: "center",
                verticalAlign: "middle",
              },
            },
            "Hex",
          ),
          createElement(
            Text,
            {
              id: "member-text",
              name: "Member Text",
              style: {
                position: "absolute",
                left: 160,
                top: 120,
                width: 140,
                height: 40,
                fontFamily: jostFont,
                fontSize: 14,
                color: "#0F172A",
              },
            },
            "Group Label",
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "preset-adjustments" },
        createElement(Shape, {
          id: "adjusted-star-a",
          name: "Adjusted Star A",
          geometry: preset("star5", { adj: 29_000 }),
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 120,
            height: 96,
            background: "#F59E0B",
          },
        }),
        createElement(Shape, {
          id: "adjusted-star-b",
          name: "Adjusted Star B",
          geometry: preset("star5", { adj: 29_000 }),
          style: {
            position: "absolute",
            left: 180,
            top: 24,
            width: 120,
            height: 96,
            background: "#F97316",
          },
        }),
        createElement(Shape, {
          id: "adjusted-hexagon",
          name: "Adjusted Hexagon",
          geometry: preset("hexagon", { adj: 25_000 }),
          style: {
            position: "absolute",
            left: 336,
            top: 24,
            width: 120,
            height: 96,
            background: "#0EA5E9",
          },
        }),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "shapes-and-fills" }).append(
        shape({
          id: "preset-solid",
          name: "Preset Solid",
          geometry: "roundRect",
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 140,
            height: 72,
            background: "#2563EB",
            border: { color: "#1E293B", width: 3, style: "dashed" },
            rotate: 15,
            boxShadow: {
              color: { color: "#000000", alpha: 0.35 },
              blur: 4,
              distance: 4,
              angle: 90,
            },
            zIndex: 1,
          },
        }),
        shape({
          id: "preset-linear-grad",
          name: "Preset Linear",
          geometry: "ellipse",
          style: {
            position: "absolute",
            left: 190,
            top: 24,
            width: 130,
            height: 76,
            background: linearGradient(135, "#1D4ED8", "#0EA5E9"),
            opacity: 0.8,
            softEdge: 4,
            zIndex: 2,
          },
        }),
        shape({
          id: "preset-image-fill",
          name: "Preset ImageFill",
          geometry: "rect",
          style: {
            position: "absolute",
            left: 344,
            top: 24,
            width: 120,
            height: 76,
            background: { image: sampleFillPng },
            border: { color: "#0F172A", width: 2 },
          },
        }),
        line({
          id: "arrow-connector",
          name: "Arrow Connector",
          stroke: {
            color: "#DC2626",
            width: 2,
            startArrow: "oval",
            endArrow: "triangle",
          },
          style: {
            position: "absolute",
            left: 488,
            top: 56,
            width: 120,
            height: 2,
            flipH: true,
          },
        }),
        shape({
          id: "custom-radial",
          name: "Custom Radial",
          geometry: customBezierShape,
          style: {
            position: "absolute",
            left: 24,
            top: 140,
            width: 140,
            height: 100,
            flipV: true,
            background: radialGradient("#FEF3C7", "#D97706"),
            border: { color: "#78350F", width: 2 },
          },
        }),
        shape({
          id: "front-amber",
          name: "Front Amber",
          style: {
            position: "absolute",
            left: 220,
            top: 150,
            width: 100,
            height: 70,
            background: "#F59E0B",
            zIndex: 5,
          },
        }),
        shape({
          id: "back-slate",
          name: "Back Slate",
          style: {
            position: "absolute",
            left: 260,
            top: 180,
            width: 100,
            height: 70,
            background: "#334155",
            zIndex: 1,
          },
        }),
      ),
      slide({ id: "groups-and-layout" }).append(
        group({
          id: "outer-group",
          name: "Outer Cluster",
          style: { rotate: 12 },
        }).append(
          shape({
            id: "member-shape",
            name: "Member Shape",
            geometry: "hexagon",
            style: {
              position: "absolute",
              left: 32,
              top: 36,
              width: 110,
              height: 64,
              background: "#10B981",
            },
          }),
          group({
            id: "inner-group",
            name: "Inner Cluster",
            style: { rotate: -18 },
          }).append(
            shape({
              id: "nested-leaf",
              name: "Nested Leaf",
              geometry: "diamond",
              style: {
                position: "absolute",
                left: 80,
                top: 124,
                width: 90,
                height: 64,
                background: "#EC4899",
                flipH: true,
              },
            }),
          ),
        ),
        box({
          id: "transparent-flex",
          style: {
            position: "absolute",
            left: 340,
            top: 36,
            width: 260,
            display: "flex",
            flexDirection: "column",
            gap: 12,
          },
        }).append(
          box({
            id: "visible-card",
            style: {
              padding: 12,
              display: "flex",
              flexDirection: "row",
              gap: 10,
              background: "#EFF6FF",
              border: { color: "#2563EB", width: 2 },
              borderRadius: 10,
            },
          }).append(
            shape({
              id: "boxed-badge",
              name: "Boxed Badge",
              style: { width: 48, height: 24, background: "#1D4ED8" },
            }),
          ),
        ),
      ),
      slide({ id: "shape-and-group-text" }).append(
        shape("Solid", {
          id: "text-shape",
          name: "Preset Text",
          geometry: "roundRect",
          style: {
            position: "absolute",
            left: 24,
            top: 28,
            width: 160,
            height: 64,
            background: "#1E40AF",
            fontFamily: jostFont,
            fontSize: 14,
            color: "#FFFFFF",
            align: "center",
            verticalAlign: "middle",
          },
        }),
        group({ id: "text-group", name: "Text Cluster" }).append(
          shape("Hex", {
            id: "labeled-hex",
            name: "Labeled Hex",
            geometry: "hexagon",
            style: {
              position: "absolute",
              left: 24,
              top: 120,
              width: 110,
              height: 64,
              background: "#10B981",
              fontFamily: jostFont,
              fontSize: 13,
              color: "#FFFFFF",
              align: "center",
              verticalAlign: "middle",
            },
          }),
          text("Group Label", {
            id: "member-text",
            name: "Member Text",
            style: {
              position: "absolute",
              left: 160,
              top: 120,
              width: 140,
              height: 40,
              fontFamily: jostFont,
              fontSize: 14,
              color: "#0F172A",
            },
          }),
        ),
      ),
      slide({ id: "preset-adjustments" }).append(
        shape({
          id: "adjusted-star-a",
          name: "Adjusted Star A",
          geometry: preset("star5", { adj: 29_000 }),
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 120,
            height: 96,
            background: "#F59E0B",
          },
        }),
        shape({
          id: "adjusted-star-b",
          name: "Adjusted Star B",
          geometry: preset("star5", { adj: 29_000 }),
          style: {
            position: "absolute",
            left: 180,
            top: 24,
            width: 120,
            height: 96,
            background: "#F97316",
          },
        }),
        shape({
          id: "adjusted-hexagon",
          name: "Adjusted Hexagon",
          geometry: preset("hexagon", { adj: 25_000 }),
          style: {
            position: "absolute",
            left: 336,
            top: 24,
            width: 120,
            height: 96,
            background: "#0EA5E9",
          },
        }),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.slides.length, 4);
    assert.equal(validation.slides[0]?.objects.length, 7);
    assert.equal(validation.slides[1]?.objects.length, 3);
    assert.equal(validation.slides[2]?.objects.length, 2);
    assert.equal(validation.slides[3]?.objects.length, 3);
  },
};

export const shapeMechanismVerifications: Pick<
  ExhaustiveMechanismVerificationMap,
  | "preset-shape"
  | "custom-geometry-shape"
  | "solid-fill"
  | "gradient-fill"
  | "image-fill"
> = {
  "preset-shape": {
    scenario: shapeAndGroupRoundtripScenario,
    async assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      const s1 = validation.slides[0]!;
      const presetSolid = s1.objects.find((o) => o.name === "Preset Solid");
      assert.equal(presetSolid?.geometry, "roundRect");
      assert.equal(presetSolid?.rotationDegrees, 15);
      const presetLinear = s1.objects.find((o) => o.name === "Preset Linear");
      assert.equal(presetLinear?.geometry, "ellipse");
      const presetImage = s1.objects.find((o) => o.name === "Preset ImageFill");
      assert.equal(presetImage?.geometry, "rect");
      const arrow = s1.objects.find((o) => o.name === "Arrow Connector");
      assert.equal(arrow?.kind, "line");
      assert.equal(arrow?.geometry, "straightConnector1");
      // Verify zIndex ordering in PPTX shape tree: Back Slate precedes Front Amber.
      const backIdx = s1.objects.findIndex((o) => o.name === "Back Slate");
      const frontIdx = s1.objects.findIndex((o) => o.name === "Front Amber");
      assert.ok(backIdx >= 0 && frontIdx > backIdx, `${stage} z-order`);

      const s3 = validation.slides[2]!;
      const textShape = s3.objects.find((o) => o.name === "Preset Text");
      assert.equal(textShape?.text?.text, "Solid");

      const slide1Xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      assert.match(slide1Xml, /<a:headEnd type="oval"\/>/u);
      assert.match(slide1Xml, /<a:tailEnd type="triangle"\/>/u);
      assert.match(slide1Xml, /<a:outerShdw/u);
      assert.match(slide1Xml, /<a:softEdge/u);

      if (stage === "initial") {
        const parts = unzipSync(pptx);
        const slidePart = "ppt/slides/slide4.xml";
        const adjustmentXml = strFromU8(parts[slidePart]!);
        assert.match(
          adjustmentXml,
          /<a:gd name="vf" fmla="val 110557"\/>/u,
          "adjusted star must write its complete ordered guide list",
        );
        parts[slidePart] = strToU8(
          adjustmentXml.replaceAll(
            '<a:gd name="vf" fmla="val 110557"/>',
            '<a:gd name="vf" fmla="val 100000"/><a:gd name="adj4" fmla="val 123"/><a:gd name="adj" fmla="val 2147483648"/>',
          ),
        );
        const recovered = await importPptx(zipSync(parts));
        assert.deepEqual(
          recovered.report.diagnostics
            .flatMap((diagnostic) =>
              diagnostic.code === "unsupported-mechanism" &&
              diagnostic.localName === "gd" &&
              diagnostic.mechanismHint !== undefined
                ? [diagnostic.mechanismHint]
                : [],
            )
            .toSorted((left, right) => left.localeCompare(right)),
          [
            "geometry-adjust:adj4",
            "geometry-adjust:adj4",
            "geometry-adjust:vf",
            "geometry-adjust:vf",
          ],
        );
        assert.equal(
          recovered.report.diagnostics.filter(
            (diagnostic) =>
              diagnostic.code === "invalid-xml-value" &&
              diagnostic.attributeOrElement === "a:gd" &&
              diagnostic.rawValue?.includes("2147483648"),
          ).length,
          2,
        );
        const importedSlides = recovered.document.children.filter(
          (child): child is CommonNode =>
            child instanceof CommonNode && child.kind === "slide",
        );
        const importedPage = importedSlides[3];
        assert.ok(importedPage !== undefined);
        const importedStar = findShapeNodeByName(
          importedPage,
          "Adjusted Star A",
        );
        assert.ok(importedStar !== undefined);
        assert.deepEqual(
          JSON.parse(JSON.stringify(importedStar.props["geometry"])),
          {
            type: "preset",
            name: "star5",
            adjust: { adj: 29_000 },
          },
        );
        const importedHexagon = findShapeNodeByName(
          importedPage,
          "Adjusted Hexagon",
        );
        assert.ok(importedHexagon !== undefined);
        assert.equal(importedHexagon.props["geometry"], "hexagon");
      }

      // Slide 2: transparent Box disappeared, visible Box became editable roundRect Shape before Boxed Badge.
      const s2 = validation.slides[1]!;
      assert.equal(s2.objects.length, 3);
      assert.equal(s2.objects[1]?.geometry, "roundRect");
      assert.deepEqual(s2.objects[1]?.boxEmu, {
        x: 340 * 9525,
        y: 36 * 9525,
        width: 260 * 9525,
        height: 48 * 9525,
      });
      assert.equal(s2.objects[2]?.name, "Boxed Badge");
      assert.deepEqual(s2.objects[2]?.boxEmu, {
        x: 352 * 9525,
        y: 48 * 9525,
        width: 48 * 9525,
        height: 24 * 9525,
      });
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.equal(roundtrip.pages.length, 4);
      assert.deepEqual(roundtrip.pages[0]?.errors, []);
      assert.ok((roundtrip.pages[0]?.svg ?? "").includes("<path "));
    },
  },
  "custom-geometry-shape": {
    scenario: shapeAndGroupRoundtripScenario,
    assertNative({ stage, pptx, validation, importedDocument }) {
      const prefix = `[${shapeAndGroupRoundtripScenario.id}:${stage}:Custom Radial]`;
      assert.equal(validation.errors.length, 0, `${prefix} validation errors`);
      const custom = validation.slides[0]!.objects.find(
        (o) => o.name === "Custom Radial",
      );
      assert.equal(custom?.geometry, "custom", `${prefix} geometry kind`);
      assert.deepEqual(
        custom?.boxEmu,
        {
          x: 24 * 9525,
          y: 140 * 9525,
          width: 140 * 9525,
          height: 100 * 9525,
        },
        `${prefix} boxEmu`,
      );
      const slide1Xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      const customRadialXml = extractShapeXmlByName(slide1Xml, "Custom Radial");
      assert.match(customRadialXml, /flipV="1"/u, `${prefix} flipV="1"`);
      assert.match(
        customRadialXml,
        /<a:path w="100000" h="100000">/u,
        `${prefix} path viewBox`,
      );
      assert.match(
        customRadialXml,
        /<a:moveTo><a:pt x="10000" y="80000"\/><\/a:moveTo>/u,
        `${prefix} moveTo control point`,
      );
      assert.match(
        customRadialXml,
        /<a:cubicBezTo><a:pt x="10000" y="15000"\/><a:pt x="90000" y="15000"\/><a:pt x="90000" y="80000"\/><\/a:cubicBezTo>/u,
        `${prefix} cubicBezTo control points`,
      );
      assert.match(
        customRadialXml,
        /<a:quadBezTo><a:pt x="50000" y="95000"\/><a:pt x="10000" y="80000"\/><\/a:quadBezTo>/u,
        `${prefix} quadBezTo control points`,
      );
      assert.match(customRadialXml, /<a:close\/>/u, `${prefix} close command`);

      if (stage === "roundtrip" && importedDocument !== undefined) {
        const slide1 = findFirstSlideNode(importedDocument);
        assert.ok(slide1 !== undefined, `${prefix} imported slide1`);
        const importedCustom = findShapeNodeByName(slide1, "Custom Radial");
        assert.ok(
          importedCustom !== undefined,
          `${prefix} imported Custom Radial node`,
        );
        assert.deepEqual(
          JSON.parse(JSON.stringify(importedCustom.props["geometry"])),
          {
            type: "custom",
            width: 100,
            height: 100,
            paths: [{ commands: customBezierShape.paths[0]!.commands }],
          },
          `${prefix} imported geometry commands and control points`,
        );
      }
    },
    async assertPaint({
      initial,
      roundtrip,
      initialResolution,
      roundtripResolution,
    }) {
      const expectedPath =
        'd="M38 220 C38 155 150 155 150 220 Q94 235 38 220 Z"';
      for (const [phase, preview, resolution] of [
        ["paint:initial", initial, initialResolution],
        ["paint:roundtrip", roundtrip, roundtripResolution],
      ] as const) {
        const prefix = `[${shapeAndGroupRoundtripScenario.id}:${phase}:Custom Radial]`;
        const page = preview.pages[0];
        assert.ok(page !== undefined, `${prefix} missing page 1`);
        assert.deepEqual(page.errors, [], `${prefix} errors`);
        assert.ok(
          page.svg?.includes(expectedPath),
          `${prefix} expected SVG path ${expectedPath}`,
        );
        const pngPreview = await paintPng(resolution);
        const png = pngPreview.pages[0]?.png;
        assert.ok(png instanceof Uint8Array, `${prefix} expected PNG`);
        const decoded = decodePng(png);
        const offset = (190 * decoded.width + 94) * 4;
        const r = decoded.data[offset] ?? 0;
        const g = decoded.data[offset + 1] ?? 0;
        const b = decoded.data[offset + 2] ?? 0;
        assert.ok(
          !(r === 255 && g === 255 && b === 255) && r > 200 && g > 120,
          `${prefix} expected warm radial-gradient pixel at (94, 190), got rgb(${r}, ${g}, ${b})`,
        );
      }
    },
  },
  "solid-fill": {
    scenario: shapeAndGroupRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      const slide1Xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      assert.match(slide1Xml, /<a:solidFill><a:srgbClr val="2563EB"\/>/u);
    },
    assertPaint({ initial, roundtrip }) {
      assert.ok(initial.pages[0]?.svg?.includes('fill="#2563EB"'));
      assert.ok(roundtrip.pages[0]?.svg?.includes('fill="#2563EB"'));
    },
  },
  "gradient-fill": {
    scenario: shapeAndGroupRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      const slide1Xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      assert.match(slide1Xml, /<a:gradFill/u);
      assert.match(slide1Xml, /<a:lin /u);
      assert.match(slide1Xml, /<a:path path="circle">/u);
    },
    assertPaint({ initial, roundtrip }) {
      assert.ok(initial.pages[0]?.svg?.includes("<linearGradient"));
      assert.ok(initial.pages[0]?.svg?.includes("<radialGradient"));
      assert.ok(roundtrip.pages[0]?.svg?.includes("<linearGradient"));
      assert.ok(roundtrip.pages[0]?.svg?.includes("<radialGradient"));
    },
  },
  "image-fill": {
    scenario: shapeAndGroupRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} errors`);
      const parts = unzipSync(pptx);
      const slide1Xml = strFromU8(parts["ppt/slides/slide1.xml"]!);
      assert.match(slide1Xml, /<a:blipFill/u);
      assert.ok(
        Object.keys(parts).some((part) => part.startsWith("ppt/media/")),
        `${stage} expected embedded media part for image fill`,
      );
    },
    assertPaint({ initial, roundtrip }) {
      assert.ok(initial.pages[0]?.svg?.includes("<pattern "));
      assert.ok(roundtrip.pages[0]?.svg?.includes("<pattern "));
    },
  },
};
