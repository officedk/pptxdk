import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { createMorphScope } from "@pptxdk/core";
import { boxCapability } from "@pptxdk/core/capabilities/box";
import { groupCapability } from "@pptxdk/core/capabilities/group";
import {
  fade,
  motionSchedule,
  type MotionSchedule,
} from "@pptxdk/core/capabilities/motion";
import { path } from "@pptxdk/core/capabilities/shape";
import { shapeCapability } from "@pptxdk/core/capabilities/shape";
import { transitions } from "@pptxdk/core/capabilities/transition";
import {
  box,
  cell,
  chart,
  deck,
  font,
  group,
  image,
  row,
  shape,
  slide,
  table,
  text,
} from "@pptxdk/core/document";
import { BuildError } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { encodePng } from "@pptxdk/preview/png";
import { strFromU8, unzipSync } from "fflate";
import { createElement } from "react";
import { expect } from "vitest";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Box } from "../../../adapters.ts";
import { Cell } from "../../../adapters.ts";
import { Chart } from "../../../adapters.ts";
import { Group } from "../../../adapters.ts";
import { Image } from "../../../adapters.ts";
import { Row } from "../../../adapters.ts";
import { Shape } from "../../../adapters.ts";
import { Table } from "../../../adapters.ts";
import { Text } from "../../../adapters.ts";
import { Deck, Slide, expandDocument } from "../../../adapters.ts";

const corruptGroupMemberPng = (() => {
  const png = { width: 4, height: 4, data: new Uint8Array(4 * 4 * 4) };
  png.data.fill(255);
  const bytes = encodePng(png);
  const idat = Buffer.from(bytes).indexOf(Buffer.from("IDAT"));
  bytes[idat + 6] = (bytes[idat + 6] ?? 0) ^ 0xff;
  bytes[idat + 7] = (bytes[idat + 7] ?? 0) ^ 0xff;
  return bytes;
})();

const jostRegularBytes = readFileSync(
  new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
);

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: jostRegularBytes,
  },
]);

function withSyntheticFontTable(source: Buffer, tag: string): Uint8Array {
  const numTables = source.readUInt16BE(4);
  const headerSize = 12 + numTables * 16;
  const nextNumTables = numTables + 1;
  const nextHeaderSize = 12 + nextNumTables * 16;
  const records: {
    tag: string;
    checkSum: number;
    offset: number;
    length: number;
  }[] = [];
  for (let i = 0; i < numTables; i++) {
    const off = 12 + i * 16;
    records.push({
      tag: source.subarray(off, off + 4).toString("ascii"),
      checkSum: source.readUInt32BE(off + 4),
      offset: source.readUInt32BE(off + 8) + 16,
      length: source.readUInt32BE(off + 12),
    });
  }
  records.push({
    tag,
    checkSum: 0,
    offset: source.length + 16,
    length: 16,
  });
  records.sort((a, b) => (a.tag < b.tag ? -1 : a.tag > b.tag ? 1 : 0));
  const out = Buffer.alloc(source.length + 32);
  source.copy(out, 0, 0, 12);
  out.writeUInt16BE(nextNumTables, 4);
  const entrySelector = Math.floor(Math.log2(nextNumTables));
  const searchRange = (1 << entrySelector) * 16;
  out.writeUInt16BE(searchRange, 6);
  out.writeUInt16BE(entrySelector, 8);
  out.writeUInt16BE(nextNumTables * 16 - searchRange, 10);
  for (let i = 0; i < records.length; i++) {
    const off = 12 + i * 16;
    out.write(records[i]!.tag, off, 4, "ascii");
    out.writeUInt32BE(records[i]!.checkSum, off + 4);
    out.writeUInt32BE(records[i]!.offset, off + 8);
    out.writeUInt32BE(records[i]!.length, off + 12);
  }
  source.copy(out, nextHeaderSize, headerSize);
  return new Uint8Array(out);
}

const colrJostFont = font(
  "ColrJost",
  [{ weight: 400, data: withSyntheticFontTable(jostRegularBytes, "COLR") }],
  { substitute: true },
);

const notoFont = font("Noto Sans CJK SC", [
  {
    weight: 400,
    data: readFileSync(
      new URL(
        "../../../../assets/fonts/NotoSansSC-Regular.woff2",
        import.meta.url,
      ),
    ),
  },
]);

const trianglePath = path("M0 0 L100 0 L0 100 Z", { viewBox: [100, 100] });

const morphScope = createMorphScope();
const groupMorphKey = morphScope.handle("group-morph-card");

const groupChartData = [
  {
    kind: "column" as const,
    data: {
      kind: "shared-categories" as const,
      categories: ["Q1", "Q2"],
    },
    series: [{ name: "Series", values: [1, 2] }],
  },
];

export const groupPositiveScenario: CapabilityScenario = {
  id: "group-native-composition-and-transforms",
  capability: "group",
  description:
    "Dual-author Group scenario covering loose and layout-participating Groups containing Text, Shape, Box, nested rotated Groups, flipped members, inherited container text style, Motion members, Morph continuity, and slide links.",
  visualCheckpoints: [
    "Page 1 (group-hierarchy-and-transforms): light slate #F8FAFC canvas; top-left blue-bordered card (#EFF6FF fill, 2px #2563EB border) holds a #1D4ED8 badge shape and text '原生组合 Native Group' overlapped at top-right by an amber #F59E0B tag shape; on the right half, a 20deg clockwise rotated cluster contains an emerald green triangle (#10B981) and a nested -35deg rotated inner group holding a horizontally flipped pink triangle (#DB2777) above a dark slate #1E293B 'Nested' caption box.",
    "Page 2 (group-layout-morph-and-link): white canvas; light gray #F1F5F9 Flex container frames a -6deg tilted Group on the left (dark teal #0F766E rectangle beside mint #CCFBF1 'Morph & Link' text card) followed on the right by an amber #FEF3C7 sibling Box with text 'Sibling card follows layout-sized Group cleanly.'",
    "Page 3 (group-morph-target): white canvas; centered 8deg rotated Group shows a sky-blue #0284C7 rectangle beside a deep-blue #0369A1 'Morphed Group' card.",
  ],
  nativeCheckpoints: [
    "Open exported PPTX in PowerPoint/WPS and verify Groups remain native <p:grpSp> containers preserving member <p:sp> hierarchy, nested <p:grpSp> rotation, Morph matching name, and <a:hlinkClick> on Page 2 Group.",
  ],
  jsx() {
    return createElement(
      Deck,
      {
        width: 640,
        height: 360,
        theme: {
          colors: { accent1: "#1D4ED8", lt1: "#FFFFFF" },
          fonts: { major: jostFont, minor: jostFont },
        },
      },
      createElement(
        Slide,
        { id: "group-hierarchy-and-transforms", background: "#F8FAFC" },
        createElement(
          Group,
          {
            id: "badge-group",
            style: { color: "lt1" },
            enter: fade({ duration: 400 }),
          },
          createElement(
            Box,
            {
              id: "badge-card",
              style: {
                position: "absolute",
                left: 28,
                top: 28,
                width: 240,
                padding: 12,
                display: "flex",
                flexDirection: "column",
                gap: 8,
                background: "#EFF6FF",
                border: { color: "#2563EB", width: 2, style: "solid" },
              },
            },
            createElement(Shape, {
              id: "badge-dot",
              style: { width: 48, height: 22, background: "accent1" },
            }),
            createElement(
              Text,
              {
                id: "badge-title",
                style: { fontFamily: notoFont, fontSize: 16, color: "#0F172A" },
              },
              "原生组合 Native Group",
            ),
          ),
          createElement(
            Shape,
            {
              id: "badge-tag",
              geometry: "roundRect",
              style: {
                position: "absolute",
                left: 204,
                top: 40,
                width: 52,
                height: 24,
                background: "#F59E0B",
                opacity: 0.85,
                fontFamily: jostFont,
                fontSize: 11,
                align: "center",
                verticalAlign: "middle",
              },
            },
            "TAG",
          ),
        ),
        createElement(
          Group,
          {
            id: "rotated-outer",
            name: "Rotated Cluster",
            style: { rotate: 20 },
          },
          createElement(Shape, {
            id: "triangle-base",
            geometry: trianglePath,
            style: {
              position: "absolute",
              left: 350,
              top: 70,
              width: 110,
              height: 110,
              background: "#10B981",
            },
          }),
          createElement(
            Group,
            {
              id: "nested-inner",
              style: { rotate: -35 },
            },
            createElement(Shape, {
              id: "flipped-triangle",
              geometry: trianglePath,
              style: {
                position: "absolute",
                left: 470,
                top: 120,
                width: 85,
                height: 75,
                background: "#DB2777",
                flipH: true,
              },
            }),
            createElement(
              Shape,
              {
                id: "flipped-arrow",
                geometry: "rightArrow",
                style: {
                  position: "absolute",
                  left: 370,
                  top: 208,
                  width: 76,
                  height: 36,
                  background: "#0EA5E9",
                  flipH: true,
                  opacity: 0.75,
                  fontFamily: jostFont,
                  fontSize: 12,
                  color: "#FFFFFF",
                  align: "center",
                  verticalAlign: "middle",
                },
              },
              "Go",
            ),
            createElement(
              Text,
              {
                id: "inner-caption",
                style: {
                  position: "absolute",
                  left: 455,
                  top: 208,
                  width: 110,
                  fontFamily: jostFont,
                  fontSize: 14,
                  color: "#FFFFFF",
                  background: "#1E293B",
                  padding: 6,
                  align: "center",
                },
              },
              "Nested",
            ),
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "group-layout-morph-and-link", background: "#FFFFFF" },
        createElement(
          Box,
          {
            id: "layout-row",
            style: {
              position: "absolute",
              left: 32,
              top: 40,
              width: 576,
              display: "flex",
              flexDirection: "row",
              gap: 24,
              alignItems: "flex-start",
              padding: 16,
              background: "#F1F5F9",
              border: { color: "#CBD5E1", width: 1, style: "solid" },
            },
          },
          createElement(
            Group,
            {
              id: "morph-group",
              morphKey: groupMorphKey,
              link: { id: "group-hierarchy-and-transforms" },
              style: {
                display: "flex",
                flexDirection: "row",
                gap: 10,
                width: 220,
                height: 110,
                padding: 12,
                rotate: -6,
              },
            },
            createElement(Shape, {
              id: "left-pill",
              style: { width: 80, height: 86, background: "#0F766E" },
            }),
            createElement(
              Text,
              {
                id: "right-note",
                style: {
                  width: 106,
                  fontFamily: jostFont,
                  fontSize: 15,
                  color: "#0F172A",
                  background: "#CCFBF1",
                  padding: 8,
                },
              },
              "Morph & Link",
            ),
          ),
          createElement(
            Box,
            {
              id: "sibling-card",
              style: {
                width: 290,
                padding: 14,
                background: "#FEF3C7",
                border: { color: "#D97706", width: 2, style: "solid" },
              },
            },
            createElement(
              Text,
              {
                id: "sibling-copy",
                style: { fontFamily: jostFont, fontSize: 15, color: "#78350F" },
              },
              "Sibling card follows layout-sized Group cleanly.",
            ),
          ),
        ),
      ),
      createElement(
        Slide,
        {
          id: "group-morph-target",
          background: "#FFFFFF",
          transition: transitions.morph({ fallback: transitions.fade() }),
        },
        createElement(
          Group,
          {
            id: "morph-group-end",
            morphKey: groupMorphKey,
            style: {
              position: "absolute",
              left: 150,
              top: 100,
              width: 340,
              height: 140,
              display: "flex",
              flexDirection: "row",
              gap: 14,
              padding: 16,
              rotate: 8,
            },
          },
          createElement(Shape, {
            id: "end-pill",
            style: { width: 110, height: 108, background: "#0284C7" },
          }),
          createElement(
            Text,
            {
              id: "end-note",
              style: {
                width: 184,
                fontFamily: jostFont,
                fontSize: 18,
                color: "#FFFFFF",
                background: "#0369A1",
                padding: 10,
              },
            },
            "Morphed Group",
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "group-data-members", background: "#FFFFFF" },
        createElement(
          Group,
          {
            id: "data-group",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 400,
              height: 220,
              display: "flex",
              flexDirection: "column",
              gap: 8,
            },
          },
          createElement(Chart, {
            id: "group-chart",
            groups: groupChartData,
            style: { width: 200, height: 120 },
          }),
          createElement(
            Table,
            {
              id: "group-table",
              columns: ["1fr", "1fr"],
              style: { width: 200 },
            },
            createElement(
              Row,
              { style: { height: 30 } },
              createElement(Cell, { style: { fontFamily: jostFont } }, "A"),
              createElement(Cell, { style: { fontFamily: jostFont } }, "B"),
            ),
          ),
        ),
      ),
    );
  },
  document() {
    return deck({
      width: 640,
      height: 360,
      theme: {
        colors: { accent1: "#1D4ED8", lt1: "#FFFFFF" },
        fonts: { major: jostFont, minor: jostFont },
      },
    }).append(
      slide({
        id: "group-hierarchy-and-transforms",
        background: "#F8FAFC",
      }).append(
        group({
          id: "badge-group",
          style: { color: "lt1" },
          enter: fade({ duration: 400 }),
        }).append(
          box({
            id: "badge-card",
            style: {
              position: "absolute",
              left: 28,
              top: 28,
              width: 240,
              padding: 12,
              display: "flex",
              flexDirection: "column",
              gap: 8,
              background: "#EFF6FF",
              border: { color: "#2563EB", width: 2, style: "solid" },
            },
          }).append(
            shape({
              id: "badge-dot",
              style: { width: 48, height: 22, background: "accent1" },
            }),
            text("原生组合 Native Group", {
              id: "badge-title",
              style: { fontFamily: notoFont, fontSize: 16, color: "#0F172A" },
            }),
          ),
          shape("TAG", {
            id: "badge-tag",
            geometry: "roundRect",
            style: {
              position: "absolute",
              left: 204,
              top: 40,
              width: 52,
              height: 24,
              background: "#F59E0B",
              opacity: 0.85,
              fontFamily: jostFont,
              fontSize: 11,
              align: "center",
              verticalAlign: "middle",
            },
          }),
        ),
        group({
          id: "rotated-outer",
          name: "Rotated Cluster",
          style: { rotate: 20 },
        }).append(
          shape({
            id: "triangle-base",
            geometry: trianglePath,
            style: {
              position: "absolute",
              left: 350,
              top: 70,
              width: 110,
              height: 110,
              background: "#10B981",
            },
          }),
          group({
            id: "nested-inner",
            style: { rotate: -35 },
          }).append(
            shape({
              id: "flipped-triangle",
              geometry: trianglePath,
              style: {
                position: "absolute",
                left: 470,
                top: 120,
                width: 85,
                height: 75,
                background: "#DB2777",
                flipH: true,
              },
            }),
            shape("Go", {
              id: "flipped-arrow",
              geometry: "rightArrow",
              style: {
                position: "absolute",
                left: 370,
                top: 208,
                width: 76,
                height: 36,
                background: "#0EA5E9",
                flipH: true,
                opacity: 0.75,
                fontFamily: jostFont,
                fontSize: 12,
                color: "#FFFFFF",
                align: "center",
                verticalAlign: "middle",
              },
            }),
            text("Nested", {
              id: "inner-caption",
              style: {
                position: "absolute",
                left: 455,
                top: 208,
                width: 110,
                fontFamily: jostFont,
                fontSize: 14,
                color: "#FFFFFF",
                background: "#1E293B",
                padding: 6,
                align: "center",
              },
            }),
          ),
        ),
      ),
      slide({
        id: "group-layout-morph-and-link",
        background: "#FFFFFF",
      }).append(
        box({
          id: "layout-row",
          style: {
            position: "absolute",
            left: 32,
            top: 40,
            width: 576,
            display: "flex",
            flexDirection: "row",
            gap: 24,
            alignItems: "flex-start",
            padding: 16,
            background: "#F1F5F9",
            border: { color: "#CBD5E1", width: 1, style: "solid" },
          },
        }).append(
          group({
            id: "morph-group",
            morphKey: groupMorphKey,
            link: { id: "group-hierarchy-and-transforms" },
            style: {
              display: "flex",
              flexDirection: "row",
              gap: 10,
              width: 220,
              height: 110,
              padding: 12,
              rotate: -6,
            },
          }).append(
            shape({
              id: "left-pill",
              style: { width: 80, height: 86, background: "#0F766E" },
            }),
            text("Morph & Link", {
              id: "right-note",
              style: {
                width: 106,
                fontFamily: jostFont,
                fontSize: 15,
                color: "#0F172A",
                background: "#CCFBF1",
                padding: 8,
              },
            }),
          ),
          box({
            id: "sibling-card",
            style: {
              width: 290,
              padding: 14,
              background: "#FEF3C7",
              border: { color: "#D97706", width: 2, style: "solid" },
            },
          }).append(
            text("Sibling card follows layout-sized Group cleanly.", {
              id: "sibling-copy",
              style: { fontFamily: jostFont, fontSize: 15, color: "#78350F" },
            }),
          ),
        ),
      ),
      slide({
        id: "group-morph-target",
        background: "#FFFFFF",
        transition: transitions.morph({ fallback: transitions.fade() }),
      }).append(
        group({
          id: "morph-group-end",
          morphKey: groupMorphKey,
          style: {
            position: "absolute",
            left: 150,
            top: 100,
            width: 340,
            height: 140,
            display: "flex",
            flexDirection: "row",
            gap: 14,
            padding: 16,
            rotate: 8,
          },
        }).append(
          shape({
            id: "end-pill",
            style: { width: 110, height: 108, background: "#0284C7" },
          }),
          text("Morphed Group", {
            id: "end-note",
            style: {
              width: 184,
              fontFamily: jostFont,
              fontSize: 18,
              color: "#FFFFFF",
              background: "#0369A1",
              padding: 10,
            },
          }),
        ),
      ),
      slide({ id: "group-data-members", background: "#FFFFFF" }).append(
        group({
          id: "data-group",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 400,
            height: 220,
            display: "flex",
            flexDirection: "column",
            gap: 8,
          },
        }).append(
          chart({
            id: "group-chart",
            groups: groupChartData,
            style: { width: 200, height: 120 },
          }),
          table({
            id: "group-table",
            columns: ["1fr", "1fr"],
            style: { width: 200 },
          }).append(
            row({ style: { height: 30 } }).append(
              cell("A", { style: { fontFamily: jostFont } }),
              cell("B", { style: { fontFamily: jostFont } }),
            ),
          ),
        ),
      ),
    );
  },
  assert({ resolution, pptx, preview, validation }) {
    assert.equal(resolution.slides.length, 4);
    assert.equal(preview.pages.length, 4);
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
      assert.ok(page.svg?.includes("<svg"));
    }

    // Page 1: verify Locator hierarchy, transformed bounds, and Motion group members.
    const page1 = preview.pages[0]!;
    const badgeGroup = resolution
      .slide("group-hierarchy-and-transforms")
      .get("badge-group");
    const badgeObjects = badgeGroup.objects;
    assert.equal(badgeObjects[0]?.kind, "group");
    assert.deepEqual(
      badgeObjects.map((o) => o.authorId),
      ["badge-group", "badge-card", "badge-dot", "badge-title", "badge-tag"],
    );

    const outerNode = page1.nodes.find((n) => n.authorId === "rotated-outer")!;
    const innerNode = page1.nodes.find((n) => n.authorId === "nested-inner")!;
    const flippedNode = page1.nodes.find(
      (n) => n.authorId === "flipped-triangle",
    )!;
    const flippedArrowNode = page1.nodes.find(
      (n) => n.authorId === "flipped-arrow",
    )!;
    assert.ok(outerNode.bounds !== undefined);
    assert.ok(outerNode.bounds.width > outerNode.box!.width);
    assert.equal(innerNode.corners?.length, 4);
    assert.ok(flippedNode.bounds !== undefined);
    assert.equal(flippedArrowNode.corners?.length, 4);
    assert.equal(flippedArrowNode.text, "Go");
    // Exact bounds consistency: bounds bounds equal min/max of the 4 transformed corners.
    const arrowXs = flippedArrowNode.corners.map((pt) => pt.x);
    const arrowYs = flippedArrowNode.corners.map((pt) => pt.y);
    expect(flippedArrowNode.bounds!.x).toBeCloseTo(Math.min(...arrowXs), 4);
    expect(flippedArrowNode.bounds!.y).toBeCloseTo(Math.min(...arrowYs), 4);
    expect(flippedArrowNode.bounds!.width).toBeCloseTo(
      Math.max(...arrowXs) - Math.min(...arrowXs),
      4,
    );
    expect(flippedArrowNode.bounds!.height).toBeCloseTo(
      Math.max(...arrowYs) - Math.min(...arrowYs),
      4,
    );

    // Motion schedule retains group target and native animation target id.
    const slide1Motion: MotionSchedule = motionSchedule(
      resolution.report.slides[0]!,
    )!;
    const badgeEffect = slide1Motion.steps
      .flatMap((step) => step.effects)
      .find((e) => e.target.authorId === "badge-group");
    assert.equal(badgeEffect?.kind, "entrance");
    assert.equal(badgeEffect?.target.id, badgeObjects[0]?.id);
    assert.equal(badgeEffect?.preset, "fade");
    assert.equal(
      validation.slides[0]?.animations?.[0]?.effects.some(
        (e) => e.targetId === badgeObjects[0]?.id,
      ),
      true,
    );

    // Verify independent PPTX structure: <p:grpSp>, nested <p:grpSp>, morph name, and hyperlink.
    const fileSlide1 = validation.slides[0];
    const fileBadgeGroup = fileSlide1.objects.find(
      (obj) => obj.kind === "group" && obj.members?.length === 4,
    );
    assert.ok(fileBadgeGroup !== undefined);
    const fileRotatedOuter = fileSlide1.objects.find(
      (obj) => obj.name === "Rotated Cluster",
    );
    assert.equal(fileRotatedOuter?.kind, "group");
    assert.equal(fileRotatedOuter?.members?.[1]?.kind, "group");
    assert.equal(fileRotatedOuter?.members?.[1]?.members?.length, 3);

    const page2 = preview.pages[1]!;
    const morphGroupNode = page2.nodes.find(
      (n) => n.authorId === "morph-group",
    )!;
    const siblingCardNode = page2.nodes.find(
      (n) => n.authorId === "sibling-card",
    )!;
    assert.deepEqual(morphGroupNode.box, {
      x: 48,
      y: 56,
      width: 220,
      height: 110,
    });
    assert.equal(siblingCardNode.box?.x, 292);

    const unzipped = unzipSync(pptx);
    const slide1Xml = strFromU8(unzipped["ppt/slides/slide1.xml"]!);
    const slide2Xml = strFromU8(unzipped["ppt/slides/slide2.xml"]!);
    const slide3Xml = strFromU8(unzipped["ppt/slides/slide3.xml"]!);
    const theme1Xml = strFromU8(unzipped["ppt/theme/theme1.xml"]!);
    expect(slide1Xml).toContain("<p:grpSp>");
    expect(slide1Xml).toContain('<a:schemeClr val="accent1"/>');
    expect(theme1Xml).toContain("1D4ED8");
    expect(slide2Xml).toContain('name="!!group-morph-card"');
    expect(slide2Xml).toContain("<a:hlinkClick");
    expect(slide3Xml).toContain('name="!!group-morph-card"');

    const dataGroup = validation.slides[3]?.objects[0];
    assert.equal(dataGroup?.kind, "group");
    assert.deepEqual(
      dataGroup?.members?.map((member) => member.kind),
      ["chart", "table"],
    );
    assert.deepEqual(preview.pages[3]?.errors, []);
  },
};

export const groupRejectionScenario: CapabilityScenario = {
  id: "group-preview-and-continuity-rejections",
  capability: "group",
  kind: "rejection",
  description:
    "Dual-author Group rejection scenario verifying underlying resource error propagation through nested Groups (corrupt image, missing glyph on Shape text, color font on Text), morph-inside-group restriction, empty-group rejection, and missing member capability rejection.",
  visualCheckpoints: [
    "Page 1 (group-member-preview-failure): fails static preview (no PNG delivered) with located diagnostics pointing to group[bad-preview-group]/image[unsupported-member] and nested shape/text members while retaining formal PPTX.",
    "Page 2 (group-valid-sibling): white canvas with valid teal #0D9488 rectangle inside Group.",
  ],
  nativeCheckpoints: [
    "Formal PPTX retains both slides as valid native <p:grpSp> objects despite static preview rejecting corrupt image and font resource boundaries on Page 1.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 360, height: 200 },
      createElement(
        Slide,
        { id: "group-member-preview-failure" },
        createElement(
          Group,
          { id: "bad-preview-group", style: { rotate: 12 } },
          createElement(Shape, {
            id: "ok-member",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 60,
              height: 40,
              background: "#10B981",
            },
          }),
          createElement(Image, {
            id: "unsupported-member",
            src: corruptGroupMemberPng,
            style: {
              position: "absolute",
              left: 100,
              top: 20,
              width: 60,
              height: 40,
            },
          }),
          createElement(
            Group,
            { id: "nested-text-fail", style: { rotate: -8 } },
            createElement(
              Shape,
              {
                id: "missing-glyph-member",
                style: {
                  position: "absolute",
                  left: 20,
                  top: 80,
                  width: 80,
                  height: 36,
                  background: "#1E293B",
                  fontFamily: jostFont,
                  color: "#FFFFFF",
                },
              },
              "汉",
            ),
            createElement(
              Text,
              {
                id: "color-font-member",
                style: {
                  position: "absolute",
                  left: 110,
                  top: 80,
                  width: 80,
                  height: 36,
                  fontFamily: colrJostFont,
                },
              },
              "Color",
            ),
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "group-valid-sibling", background: "#FFFFFF" },
        createElement(
          Group,
          { id: "valid-group" },
          createElement(Shape, {
            id: "valid-shape",
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 100,
              height: 60,
              background: "#0D9488",
            },
          }),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 360, height: 200 }).append(
      slide({ id: "group-member-preview-failure" }).append(
        group({ id: "bad-preview-group", style: { rotate: 12 } }).append(
          shape({
            id: "ok-member",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 60,
              height: 40,
              background: "#10B981",
            },
          }),
          image({
            id: "unsupported-member",
            src: corruptGroupMemberPng,
            style: {
              position: "absolute",
              left: 100,
              top: 20,
              width: 60,
              height: 40,
            },
          }),
          group({ id: "nested-text-fail", style: { rotate: -8 } }).append(
            shape("汉", {
              id: "missing-glyph-member",
              style: {
                position: "absolute",
                left: 20,
                top: 80,
                width: 80,
                height: 36,
                background: "#1E293B",
                fontFamily: jostFont,
                color: "#FFFFFF",
              },
            }),
            text("Color", {
              id: "color-font-member",
              style: {
                position: "absolute",
                left: 110,
                top: 80,
                width: 80,
                height: 36,
                fontFamily: colrJostFont,
              },
            }),
          ),
        ),
      ),
      slide({ id: "group-valid-sibling", background: "#FFFFFF" }).append(
        group({ id: "valid-group" }).append(
          shape({
            id: "valid-shape",
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 100,
              height: 60,
              background: "#0D9488",
            },
          }),
        ),
      ),
    );
  },
  async assert({ preview }) {
    const failedPage = preview.pages[0]!;
    assert.equal(failedPage.svg, undefined);
    assert.equal(failedPage.errors.length, 3);
    assert.ok(
      failedPage.errors.some(
        (d) =>
          d.code === "preview-corrupt-image" &&
          /group\[bad-preview-group\]\/image\[unsupported-member\]/u.test(
            d.path,
          ),
      ),
    );
    assert.ok(
      failedPage.errors.some(
        (d) =>
          d.code === "preview-missing-glyph" &&
          /group\[bad-preview-group\]\/group\[nested-text-fail\]\/shape\[missing-glyph-member\]/u.test(
            d.path,
          ),
      ),
    );
    assert.ok(
      failedPage.errors.some(
        (d) =>
          d.code === "preview-unsupported-font" &&
          /group\[bad-preview-group\]\/group\[nested-text-fail\]\/text\[color-font-member\]/u.test(
            d.path,
          ),
      ),
    );
    for (const memberId of [
      "unsupported-member",
      "missing-glyph-member",
      "color-font-member",
    ]) {
      const node = failedPage.nodes.find((n) => n.authorId === memberId);
      assert.ok(node?.bounds !== undefined, memberId);
      assert.equal(node?.corners?.length, 4, memberId);
    }

    const validPage = preview.pages[1]!;
    assert.deepEqual(validPage.errors, []);
    assert.ok(validPage.svg?.includes("<svg"));

    // Build-time continuity, empty-group, and missing-capability rejections via formal builder.
    const trimmedResolve = createResolver([
      groupCapability,
      boxCapability,
      shapeCapability,
    ]);
    const trimmedBuilder = async (
      element: Parameters<typeof expandDocument>[0],
    ) => trimmedResolve(await expandDocument(element));
    await assert.rejects(
      trimmedBuilder(
        createElement(
          Deck,
          { width: 360, height: 200 },
          createElement(
            Slide,
            { id: "morph-member" },
            createElement(
              Group,
              { id: "g" },
              createElement(
                Box,
                { style: { width: 100, height: 60 } },
                createElement(Shape, {
                  id: "m",
                  morphKey: groupMorphKey,
                  style: { width: 40, height: 30 },
                }),
              ),
            ),
          ),
        ),
      ),
      (error: unknown) => {
        assert(error instanceof BuildError);
        assert.ok(
          error.diagnostics.some(
            (d) =>
              d.code === "invalid-continuity" && d.reason === "inside-group",
          ),
        );
        return true;
      },
    );
    await assert.rejects(
      trimmedBuilder(
        createElement(
          Deck,
          { width: 360, height: 200 },
          createElement(
            Slide,
            { id: "empty" },
            createElement(Group, { id: "empty-group" }),
          ),
        ),
      ),
      (error: unknown) => {
        assert(error instanceof BuildError);
        assert.ok(
          error.diagnostics.some((d) => d.code === "invalid-structure"),
        );
        return true;
      },
    );
    await assert.rejects(
      trimmedBuilder(
        createElement(
          Deck,
          { width: 360, height: 200 },
          createElement(
            Slide,
            { id: "missing-member-cap" },
            createElement(
              Group,
              { id: "g" },
              createElement(
                Text,
                {
                  style: { position: "absolute", left: 10, top: 10, width: 80 },
                },
                "Missing Text",
              ),
            ),
          ),
        ),
      ),
      (error: unknown) => {
        assert(error instanceof BuildError);
        assert.ok(
          error.diagnostics.some((d) => d.code === "missing-capability"),
        );
        return true;
      },
    );
  },
};
