import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { createElement } from "react";

import { box, deck, font, shape, slide, text } from "#/document/document.ts";
import type { CommonNode } from "#/kernel/index.ts";

import type { CapabilityScenario } from "../../../../test/acceptance-runner.ts";
import { Box } from "../../../../test/adapters.ts";
import { Shape } from "../../../../test/adapters.ts";
import { Text } from "../../../../test/adapters.ts";
import { Deck, Slide } from "../../../../test/adapters.ts";
import type { LayoutRejectionCase } from "./scenarios-layout-block-flex.ts";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL(
        "../../../../test/assets/fonts/Jost-400-Book.ttf",
        import.meta.url,
      ),
    ),
  },
  {
    weight: 700,
    data: readFileSync(
      new URL(
        "../../../../test/assets/fonts/Jost-700-Bold.ttf",
        import.meta.url,
      ),
    ),
  },
]);

const notoFont = font("Noto Sans CJK SC", [
  {
    weight: 400,
    data: readFileSync(
      new URL(
        "../../../../test/assets/fonts/NotoSansSC-Regular.woff2",
        import.meta.url,
      ),
    ),
  },
]);

export const layoutGridPositiveScenario: CapabilityScenario = {
  id: "layout-grid-semantics",
  capability: "layout:grid",
  description:
    "Dual-author Grid layout scenario covering px/auto/fr columns & rows, explicit placement & spans, percentage sizing inside grid areas, width-constrained Text wrapping driving auto row height, nested Grid <-> Flex Box combinations, container style inheritance, and out-of-bounds grid track and item geometry.",
  visualCheckpoints: [
    "Page 1 (grid-tracks-span-wrap): light #F8FAFC canvas; top full-span blue banner ('Grid Layout Dashboard' + pale blue badge) spans all 3 columns; row 2 has a 120px white left card ('Fixed 120px'), an auto-width blue card ('AutoColTrack'), and a wider emerald 1fr card whose wrapped 2-line text expands row 2 height so all three row-2 cards share the same height; row 3 has a 2-column spanning bottom-left white card and a centered purple 60%x50% Shape in column 3.",
    "Page 2 (grid-nested-flex-and-theme): white canvas; top Flex header ('Nested Flex <-> Grid & Scoped Theme'); left half holds an amber-themed nested Grid ('Scoped Theme Grid', orange Shape, and white Flex card '网格嵌套 Flex') using distinct scheme slots and inherited color; right half holds a slate-themed Flex column containing an auto-rows Grid whose top row is fixed 36px and bottom row grows with wrapped text while retaining outer theme colors.",
    "Page 3 (grid-overflow-warnings): pale rose #FEF2F2 canvas; top red-bordered 280x110 Grid lets its 180px+150px fixed columns visibly extend past the right container border; bottom dark-red-bordered Grid contains a 200x110 coral Shape intentionally overflowing its 160x80 cell (overlapping the left edge of the green Shape in column 2).",
    "Page 4 (grid-auto-stretch-and-align-content): light #F8FAFC canvas; left flex-stretched Grid without gridTemplateRows stretches two equal-height blue/green cards to fill the available height; right fixed-height Grid with alignContent: space-between pins two 40px orange/violet bars to the top and bottom of its inner box.",
  ],
  nativeCheckpoints: [
    "Open exported PPTX in PowerPoint/WPS and verify identical EMU geometry across JSX and /document builds, including retained coordinates for grid-overflow and grid-item-overflow items.",
  ],
  jsx() {
    return createElement(
      Deck,
      {
        width: 640,
        height: 360,
        theme: {
          colors: {
            lt1: "#FFFFFF",
            accent1: "#2563EB",
            dk1: "#0F172A",
            lt2: "#F1F5F9",
            accent2: "#0EA5E9",
            accent3: "#FEF3C7",
            accent4: "#D97706",
            dk2: "#78350F",
          },
        },
      },
      createElement(
        Slide,
        {
          id: "grid-tracks-span-wrap",
          background: "#F8FAFC",
          style: {
            display: "grid",
            padding: 20,
            gap: 12,
            gridTemplateColumns: "120px auto 1fr",
            gridTemplateRows: "auto auto 1fr",
          },
        },
        createElement(
          Box,
          {
            id: "grid-header",
            style: {
              gridColumn: "1 / span 3",
              gridRow: 1,
              display: "flex",
              flexDirection: "row",
              justifyContent: "space-between",
              alignItems: "center",
              padding: [8, 12],
              background: "accent1",
            },
          },
          createElement(
            Text,
            {
              id: "grid-header-title",
              style: {
                fontFamily: jostFont,
                fontSize: 16,
                fontWeight: "bold",
                color: "#FFFFFF",
                width: "auto",
                height: "auto",
              },
            },
            "Grid Layout Dashboard",
          ),
          createElement(Shape, {
            id: "grid-header-badge",
            style: { width: 72, height: 20, background: "#DBEAFE" },
          }),
        ),
        createElement(
          Box,
          {
            id: "sidebar-fixed",
            style: {
              gridColumn: 1,
              gridRow: 2,
              padding: 8,
              background: "lt1",
              border: { color: "#CBD5E1", width: 1 },
            },
          },
          createElement(
            Text,
            {
              id: "sidebar-text",
              style: {
                fontFamily: jostFont,
                fontSize: 13,
                color: "dk1",
              },
            },
            "Fixed 120px",
          ),
        ),
        createElement(
          Box,
          {
            id: "auto-col-card",
            style: {
              gridColumn: 2,
              gridRow: 2,
              padding: 8,
              background: "#EFF6FF",
              border: { color: "#3B82F6", width: 1 },
            },
          },
          createElement(
            Text,
            {
              id: "auto-col-text",
              style: {
                fontFamily: jostFont,
                fontSize: 13,
                color: "#1E3A8A",
              },
            },
            "AutoColTrack",
          ),
        ),
        createElement(
          Box,
          {
            id: "wrap-fr-card",
            style: {
              gridColumn: 3,
              gridRow: 2,
              padding: 8,
              background: "#ECFDF5",
              border: { color: "#10B981", width: 1 },
            },
          },
          createElement(
            Text,
            {
              id: "wrap-fr-text",
              style: {
                fontFamily: jostFont,
                fontSize: 13,
                lineHeight: 18,
                color: "#065F46",
              },
            },
            "Wrapped text constrained by the 1fr column width expands row 2 automatically across multiple lines",
          ),
        ),
        createElement(
          Box,
          {
            id: "span-panel",
            style: {
              gridColumn: "1 / span 2",
              gridRow: 3,
              padding: 10,
              background: "lt1",
              border: { color: "#94A3B8", width: 1 },
            },
          },
          createElement(
            Text,
            {
              id: "span-panel-text",
              style: {
                fontFamily: jostFont,
                fontSize: 13,
                color: "dk1",
              },
            },
            "Spans columns 1-2 (120px + gap + auto)",
          ),
        ),
        createElement(Shape, {
          id: "percent-cell-shape",
          style: {
            gridColumn: 3,
            gridRow: 3,
            width: "60%",
            height: "50%",
            justifySelf: "center",
            alignSelf: "center",
            background: "#7C3AED",
          },
        }),
      ),
      createElement(
        Slide,
        {
          id: "grid-nested-flex-and-theme",
          background: "#FFFFFF",
          style: {
            display: "flex",
            flexDirection: "column",
            padding: 20,
            gap: 12,
          },
        },
        createElement(
          Box,
          {
            id: "flex-top",
            style: {
              display: "flex",
              flexDirection: "row",
              justifyContent: "space-between",
              alignItems: "center",
              padding: [8, 12],
              background: "lt2",
              border: { color: "#CBD5E1", width: 1 },
            },
          },
          createElement(
            Text,
            {
              id: "flex-top-title",
              style: {
                fontFamily: jostFont,
                fontSize: 15,
                fontWeight: "bold",
                color: "dk1",
                width: "auto",
                height: "auto",
              },
            },
            "Nested Flex <-> Grid & Scoped Theme",
          ),
          createElement(Shape, {
            id: "outer-theme-dot",
            style: { width: 22, height: 22, background: "accent2" },
          }),
        ),
        createElement(
          Box,
          {
            id: "outer-grid",
            style: {
              flex: 1,
              display: "grid",
              gridTemplateColumns: "repeat(2, minmax(0, 1fr))",
              gridTemplateRows: "1fr",
              gap: 14,
            },
          },
          createElement(
            Box,
            {
              id: "nested-grid",
              style: {
                display: "grid",
                gridTemplateColumns: "1fr 1fr",
                gridTemplateRows: "auto 1fr",
                gap: 8,
                padding: 10,
                background: "accent3",
                border: { color: "accent4", width: 2 },
                color: "dk2",
              },
            },
            createElement(
              Text,
              {
                id: "scoped-grid-title",
                style: {
                  gridColumn: "1 / span 2",
                  fontFamily: jostFont,
                  fontSize: 14,
                  fontWeight: "bold",
                },
              },
              "Scoped Theme Grid",
            ),
            createElement(Shape, {
              id: "nested-shape-a",
              style: { height: "100%", background: "accent4" },
            }),
            createElement(
              Box,
              {
                id: "nested-flex-b",
                style: {
                  display: "flex",
                  flexDirection: "column",
                  justifyContent: "center",
                  alignItems: "center",
                  background: "#FFFFFF",
                  border: { color: "accent4", width: 1 },
                  padding: 6,
                },
              },
              createElement(
                Text,
                {
                  id: "nested-cjk-label",
                  style: {
                    fontFamily: notoFont,
                    fontSize: 12,
                    align: "center",
                  },
                },
                "网格嵌套 Flex",
              ),
            ),
          ),
          createElement(
            Box,
            {
              id: "right-flex",
              style: {
                display: "flex",
                flexDirection: "column",
                gap: 8,
                padding: 10,
                background: "lt2",
                border: { color: "#94A3B8", width: 1 },
              },
            },
            createElement(
              Text,
              {
                id: "right-flex-title",
                style: {
                  fontFamily: jostFont,
                  fontSize: 14,
                  fontWeight: "bold",
                  color: "dk1",
                },
              },
              "Outer Theme Preserved",
            ),
            createElement(
              Box,
              {
                id: "auto-rows-grid",
                style: {
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  gridAutoRows: "36px auto",
                  gap: 8,
                },
              },
              createElement(Shape, {
                id: "auto-r1-c1",
                style: { height: "100%", background: "accent2" },
              }),
              createElement(Shape, {
                id: "auto-r1-c2",
                style: { height: "100%", background: "#38BDF8" },
              }),
              createElement(
                Box,
                {
                  id: "auto-r2-c1",
                  style: {
                    padding: 6,
                    background: "#FFFFFF",
                    border: { color: "#CBD5E1", width: 1 },
                  },
                },
                createElement(
                  Text,
                  {
                    id: "auto-r2-c1-text",
                    style: {
                      fontFamily: jostFont,
                      fontSize: 12,
                      color: "dk1",
                    },
                  },
                  "Auto row wraps nicely here",
                ),
              ),
              createElement(Shape, {
                id: "auto-r2-c2",
                style: { height: "100%", background: "#0284C7" },
              }),
            ),
          ),
        ),
      ),
      createElement(
        Slide,
        {
          id: "grid-overflow-warnings",
          background: "#FEF2F2",
          style: {
            display: "flex",
            flexDirection: "column",
            padding: 20,
            gap: 14,
          },
        },
        createElement(
          Box,
          {
            id: "container-overflow-grid",
            style: {
              display: "grid",
              width: 280,
              height: 110,
              gridTemplateColumns: "180px 150px",
              gridTemplateRows: "70px 60px",
              gap: 10,
              padding: 10,
              background: "#FFFFFF",
              border: { color: "#EF4444", width: 2 },
            },
          },
          createElement(Shape, {
            id: "ov-c1",
            style: { height: "100%", background: "#F87171" },
          }),
          createElement(Shape, {
            id: "ov-c2",
            style: { height: "100%", background: "#FB923C" },
          }),
        ),
        createElement(
          Box,
          {
            id: "item-overflow-grid",
            style: {
              display: "grid",
              width: 420,
              height: 150,
              gridTemplateColumns: "160px 1fr",
              gridTemplateRows: "80px",
              padding: 12,
              gap: 12,
              background: "#FFFFFF",
              border: { color: "#DC2626", width: 2 },
            },
          },
          createElement(Shape, {
            id: "tall-item",
            style: { width: 200, height: 110, background: "#FCA5A5" },
          }),
          createElement(Shape, {
            id: "normal-item",
            style: { height: 60, background: "#34D399" },
          }),
        ),
      ),
      createElement(
        Slide,
        {
          id: "grid-auto-stretch-and-align-content",
          background: "#F8FAFC",
          style: {
            display: "flex",
            flexDirection: "row",
            padding: 20,
            gap: 16,
          },
        },
        createElement(
          Box,
          {
            id: "stretch-cards-grid",
            style: {
              flex: 1,
              display: "grid",
              gridTemplateColumns: "1fr 1fr",
              columnGap: 12,
              padding: 10,
              background: "#FFFFFF",
              border: { color: "#CBD5E1", width: 1 },
            },
          },
          createElement(
            Box,
            {
              id: "stretch-card-1",
              style: { padding: 8, background: "#EFF6FF" },
            },
            createElement(
              Text,
              {
                id: "stretch-card-1-text",
                style: { fontFamily: jostFont, fontSize: 13, color: "dk1" },
              },
              "Short",
            ),
          ),
          createElement(
            Box,
            {
              id: "stretch-card-2",
              style: { padding: 8, background: "#ECFDF5" },
            },
            createElement(
              Text,
              {
                id: "stretch-card-2-text",
                style: { fontFamily: jostFont, fontSize: 13, color: "dk1" },
              },
              "Wrapped card text spans more lines while both cards share stretched auto row height",
            ),
          ),
        ),
        createElement(
          Box,
          {
            id: "align-content-grid",
            style: {
              width: 240,
              height: 320,
              display: "grid",
              gridTemplateColumns: "1fr",
              padding: 10,
              rowGap: 10,
              alignContent: "space-between",
              background: "#FFFFFF",
              border: { color: "#CBD5E1", width: 1 },
            },
          },
          createElement(Shape, {
            id: "ac-row-1",
            style: { height: 40, background: "#F59E0B" },
          }),
          createElement(Shape, {
            id: "ac-row-2",
            style: { height: 40, background: "#8B5CF6" },
          }),
        ),
      ),
    );
  },
  document(): CommonNode {
    return deck({
      width: 640,
      height: 360,
      theme: {
        colors: {
          lt1: "#FFFFFF",
          accent1: "#2563EB",
          dk1: "#0F172A",
          lt2: "#F1F5F9",
          accent2: "#0EA5E9",
          accent3: "#FEF3C7",
          accent4: "#D97706",
          dk2: "#78350F",
        },
      },
    }).append(
      slide({
        id: "grid-tracks-span-wrap",
        background: "#F8FAFC",
        style: {
          display: "grid",
          padding: 20,
          gap: 12,
          gridTemplateColumns: "120px auto 1fr",
          gridTemplateRows: "auto auto 1fr",
        },
      }).append(
        box({
          id: "grid-header",
          style: {
            gridColumn: "1 / span 3",
            gridRow: 1,
            display: "flex",
            flexDirection: "row",
            justifyContent: "space-between",
            alignItems: "center",
            padding: [8, 12],
            background: "accent1",
          },
        }).append(
          text("Grid Layout Dashboard", {
            id: "grid-header-title",
            style: {
              fontFamily: jostFont,
              fontSize: 16,
              fontWeight: "bold",
              color: "#FFFFFF",
              width: "auto",
              height: "auto",
            },
          }),
          shape({
            id: "grid-header-badge",
            style: { width: 72, height: 20, background: "#DBEAFE" },
          }),
        ),
        box({
          id: "sidebar-fixed",
          style: {
            gridColumn: 1,
            gridRow: 2,
            padding: 8,
            background: "lt1",
            border: { color: "#CBD5E1", width: 1 },
          },
        }).append(
          text("Fixed 120px", {
            id: "sidebar-text",
            style: {
              fontFamily: jostFont,
              fontSize: 13,
              color: "dk1",
            },
          }),
        ),
        box({
          id: "auto-col-card",
          style: {
            gridColumn: 2,
            gridRow: 2,
            padding: 8,
            background: "#EFF6FF",
            border: { color: "#3B82F6", width: 1 },
          },
        }).append(
          text("AutoColTrack", {
            id: "auto-col-text",
            style: {
              fontFamily: jostFont,
              fontSize: 13,
              color: "#1E3A8A",
            },
          }),
        ),
        box({
          id: "wrap-fr-card",
          style: {
            gridColumn: 3,
            gridRow: 2,
            padding: 8,
            background: "#ECFDF5",
            border: { color: "#10B981", width: 1 },
          },
        }).append(
          text(
            "Wrapped text constrained by the 1fr column width expands row 2 automatically across multiple lines",
            {
              id: "wrap-fr-text",
              style: {
                fontFamily: jostFont,
                fontSize: 13,
                lineHeight: 18,
                color: "#065F46",
              },
            },
          ),
        ),
        box({
          id: "span-panel",
          style: {
            gridColumn: "1 / span 2",
            gridRow: 3,
            padding: 10,
            background: "lt1",
            border: { color: "#94A3B8", width: 1 },
          },
        }).append(
          text("Spans columns 1-2 (120px + gap + auto)", {
            id: "span-panel-text",
            style: {
              fontFamily: jostFont,
              fontSize: 13,
              color: "dk1",
            },
          }),
        ),
        shape({
          id: "percent-cell-shape",
          style: {
            gridColumn: 3,
            gridRow: 3,
            width: "60%",
            height: "50%",
            justifySelf: "center",
            alignSelf: "center",
            background: "#7C3AED",
          },
        }),
      ),
      slide({
        id: "grid-nested-flex-and-theme",
        background: "#FFFFFF",
        style: {
          display: "flex",
          flexDirection: "column",
          padding: 20,
          gap: 12,
        },
      }).append(
        box({
          id: "flex-top",
          style: {
            display: "flex",
            flexDirection: "row",
            justifyContent: "space-between",
            alignItems: "center",
            padding: [8, 12],
            background: "lt2",
            border: { color: "#CBD5E1", width: 1 },
          },
        }).append(
          text("Nested Flex <-> Grid & Scoped Theme", {
            id: "flex-top-title",
            style: {
              fontFamily: jostFont,
              fontSize: 15,
              fontWeight: "bold",
              color: "dk1",
              width: "auto",
              height: "auto",
            },
          }),
          shape({
            id: "outer-theme-dot",
            style: { width: 22, height: 22, background: "accent2" },
          }),
        ),
        box({
          id: "outer-grid",
          style: {
            flex: 1,
            display: "grid",
            gridTemplateColumns: "repeat(2, minmax(0, 1fr))",
            gridTemplateRows: "1fr",
            gap: 14,
          },
        }).append(
          box({
            id: "nested-grid",
            style: {
              display: "grid",
              gridTemplateColumns: "1fr 1fr",
              gridTemplateRows: "auto 1fr",
              gap: 8,
              padding: 10,
              background: "accent3",
              border: { color: "accent4", width: 2 },
              color: "dk2",
            },
          }).append(
            text("Scoped Theme Grid", {
              id: "scoped-grid-title",
              style: {
                gridColumn: "1 / span 2",
                fontFamily: jostFont,
                fontSize: 14,
                fontWeight: "bold",
              },
            }),
            shape({
              id: "nested-shape-a",
              style: { height: "100%", background: "accent4" },
            }),
            box({
              id: "nested-flex-b",
              style: {
                display: "flex",
                flexDirection: "column",
                justifyContent: "center",
                alignItems: "center",
                background: "#FFFFFF",
                border: { color: "accent4", width: 1 },
                padding: 6,
              },
            }).append(
              text("网格嵌套 Flex", {
                id: "nested-cjk-label",
                style: {
                  fontFamily: notoFont,
                  fontSize: 12,
                  align: "center",
                },
              }),
            ),
          ),
          box({
            id: "right-flex",
            style: {
              display: "flex",
              flexDirection: "column",
              gap: 8,
              padding: 10,
              background: "lt2",
              border: { color: "#94A3B8", width: 1 },
            },
          }).append(
            text("Outer Theme Preserved", {
              id: "right-flex-title",
              style: {
                fontFamily: jostFont,
                fontSize: 14,
                fontWeight: "bold",
                color: "dk1",
              },
            }),
            box({
              id: "auto-rows-grid",
              style: {
                display: "grid",
                gridTemplateColumns: "1fr 1fr",
                gridAutoRows: "36px auto",
                gap: 8,
              },
            }).append(
              shape({
                id: "auto-r1-c1",
                style: { height: "100%", background: "accent2" },
              }),
              shape({
                id: "auto-r1-c2",
                style: { height: "100%", background: "#38BDF8" },
              }),
              box({
                id: "auto-r2-c1",
                style: {
                  padding: 6,
                  background: "#FFFFFF",
                  border: { color: "#CBD5E1", width: 1 },
                },
              }).append(
                text("Auto row wraps nicely here", {
                  id: "auto-r2-c1-text",
                  style: {
                    fontFamily: jostFont,
                    fontSize: 12,
                    color: "dk1",
                  },
                }),
              ),
              shape({
                id: "auto-r2-c2",
                style: { height: "100%", background: "#0284C7" },
              }),
            ),
          ),
        ),
      ),
      slide({
        id: "grid-overflow-warnings",
        background: "#FEF2F2",
        style: {
          display: "flex",
          flexDirection: "column",
          padding: 20,
          gap: 14,
        },
      }).append(
        box({
          id: "container-overflow-grid",
          style: {
            display: "grid",
            width: 280,
            height: 110,
            gridTemplateColumns: "180px 150px",
            gridTemplateRows: "70px 60px",
            gap: 10,
            padding: 10,
            background: "#FFFFFF",
            border: { color: "#EF4444", width: 2 },
          },
        }).append(
          shape({
            id: "ov-c1",
            style: { height: "100%", background: "#F87171" },
          }),
          shape({
            id: "ov-c2",
            style: { height: "100%", background: "#FB923C" },
          }),
        ),
        box({
          id: "item-overflow-grid",
          style: {
            display: "grid",
            width: 420,
            height: 150,
            gridTemplateColumns: "160px 1fr",
            gridTemplateRows: "80px",
            padding: 12,
            gap: 12,
            background: "#FFFFFF",
            border: { color: "#DC2626", width: 2 },
          },
        }).append(
          shape({
            id: "tall-item",
            style: { width: 200, height: 110, background: "#FCA5A5" },
          }),
          shape({
            id: "normal-item",
            style: { height: 60, background: "#34D399" },
          }),
        ),
      ),
      slide({
        id: "grid-auto-stretch-and-align-content",
        background: "#F8FAFC",
        style: {
          display: "flex",
          flexDirection: "row",
          padding: 20,
          gap: 16,
        },
      }).append(
        box({
          id: "stretch-cards-grid",
          style: {
            flex: 1,
            display: "grid",
            gridTemplateColumns: "1fr 1fr",
            columnGap: 12,
            padding: 10,
            background: "#FFFFFF",
            border: { color: "#CBD5E1", width: 1 },
          },
        }).append(
          box({
            id: "stretch-card-1",
            style: { padding: 8, background: "#EFF6FF" },
          }).append(
            text("Short", {
              id: "stretch-card-1-text",
              style: { fontFamily: jostFont, fontSize: 13, color: "dk1" },
            }),
          ),
          box({
            id: "stretch-card-2",
            style: { padding: 8, background: "#ECFDF5" },
          }).append(
            text(
              "Wrapped card text spans more lines while both cards share stretched auto row height",
              {
                id: "stretch-card-2-text",
                style: { fontFamily: jostFont, fontSize: 13, color: "dk1" },
              },
            ),
          ),
        ),
        box({
          id: "align-content-grid",
          style: {
            width: 240,
            height: 320,
            display: "grid",
            gridTemplateColumns: "1fr",
            padding: 10,
            rowGap: 10,
            alignContent: "space-between",
            background: "#FFFFFF",
            border: { color: "#CBD5E1", width: 1 },
          },
        }).append(
          shape({
            id: "ac-row-1",
            style: { height: 40, background: "#F59E0B" },
          }),
          shape({
            id: "ac-row-2",
            style: { height: 40, background: "#8B5CF6" },
          }),
        ),
      ),
    );
  },
  assert({ author, resolution, preview, validation }) {
    assert.equal(preview.pages.length, 4, author);
    assert.deepEqual(validation.errors, [], author);

    // Page 1: px/auto/fr columns & rows, span placement, text wrapping driving auto row height, and percentage sizing.
    const page1 = preview.pages[0]!;
    assert.deepEqual(page1.errors, [], author);
    assert.ok(page1.png !== undefined, author);

    const s1 = resolution.slide("grid-tracks-span-wrap");
    const headerBox = s1.get("grid-header").box!;
    const sidebarBox = s1.get("sidebar-fixed").box!;
    const autoColBox = s1.get("auto-col-card").box!;
    const wrapCardBox = s1.get("wrap-fr-card").box!;
    const wrapTextBox = s1.get("wrap-fr-card").get("wrap-fr-text").box!;
    const spanPanelBox = s1.get("span-panel").box!;
    const percentShape = s1.get("percent-cell-shape");
    const percentShapeBox = percentShape.box!;
    assert.ok(percentShape.gridArea !== undefined, author);
    assert.ok(
      Math.abs(percentShape.gridArea.width - wrapCardBox.width) < 0.5,
      author,
    );
    assert.ok(
      Math.abs(percentShape.gridArea.height - spanPanelBox.height) < 0.5,
      author,
    );

    // Total inner width = 640 - 40 = 600; spanning all 3 columns fills 600px.
    assert.equal(headerBox.width, 600, author);
    assert.equal(sidebarBox.width, 120, author);
    assert.ok(autoColBox.width > 60 && autoColBox.width < 150, author);
    // 1fr column takes remaining width: 600 - 120 - autoColBox.width - 2*12.
    assert.ok(
      Math.abs(wrapCardBox.width - (600 - 120 - autoColBox.width - 24)) < 0.5,
      author,
    );
    // Wrapped multi-line text height drives row 2 height; all 3 cards stretch to identical height.
    assert.ok(wrapTextBox.height > 30, author);
    assert.equal(sidebarBox.height, wrapCardBox.height, author);
    assert.equal(autoColBox.height, wrapCardBox.height, author);
    // Spanning 2 columns matches col1 + gap + col2.
    assert.ok(
      Math.abs(
        spanPanelBox.width - (sidebarBox.width + 12 + autoColBox.width),
      ) < 0.5,
      author,
    );
    // Percentage child in col 3 row 3: 60% width of col 3 and 50% height of row 3, centered.
    assert.ok(
      Math.abs(percentShapeBox.width - wrapCardBox.width * 0.6) < 0.5,
      author,
    );
    assert.ok(
      Math.abs(percentShapeBox.height - spanPanelBox.height * 0.5) < 0.5,
      author,
    );
    assert.ok(percentShapeBox.x > wrapCardBox.x, author);
    assert.ok(percentShapeBox.y > spanPanelBox.y, author);

    // Page 2: Nested Grid <-> Flex Box, gridAutoRows cycling, and scheme color / container style isolation.
    const page2 = preview.pages[1]!;
    assert.deepEqual(page2.errors, [], author);
    assert.ok(page2.png !== undefined, author);

    const s2 = resolution.slide("grid-nested-flex-and-theme");
    const nestedGridBox = s2.get("outer-grid").get("nested-grid").box!;
    const rightFlexBox = s2.get("outer-grid").get("right-flex").box!;
    assert.ok(Math.abs(nestedGridBox.width - rightFlexBox.width) < 0.5, author);
    assert.equal(nestedGridBox.height, rightFlexBox.height, author);

    const autoR1C1 = s2
      .get("outer-grid")
      .get("right-flex")
      .get("auto-rows-grid")
      .get("auto-r1-c1").box!;
    const autoR2C1 = s2
      .get("outer-grid")
      .get("right-flex")
      .get("auto-rows-grid")
      .get("auto-r2-c1").box!;
    assert.equal(autoR1C1.height, 36, author);
    assert.ok(autoR2C1.height > 20, author);
    assert.ok(autoR2C1.y >= autoR1C1.y + 36 + 8 - 0.5, author);

    // Scoped theme overrides inside nested-grid must not leak to sibling right-flex.
    assert.ok(page2.svg?.includes('fill="#D97706"'), author);
    assert.ok(page2.svg?.includes('fill="#0EA5E9"'), author);

    // Page 3: Deterministic resolved box, bounds, and gridArea for overflowing tracks and items with retained PNG & PPTX.
    const page3 = preview.pages[2]!;
    assert.deepEqual(page3.errors, [], author);
    assert.ok(page3.png !== undefined, author);

    const s3 = resolution.slide("grid-overflow-warnings");
    const containerGrid = s3.get("container-overflow-grid");
    const ovC1Locator = containerGrid.get("ov-c1");
    const ovC2Locator = containerGrid.get("ov-c2");
    const ovC1 = ovC1Locator.box!;
    const ovC2 = ovC2Locator.box!;
    assert.equal(ovC1.width, 180, author);
    assert.equal(ovC1.height, 70, author);
    assert.equal(ovC2.width, 150, author);
    assert.deepEqual(
      ovC1Locator.gridArea,
      { x: 30, y: 30, width: 180, height: 70 },
      author,
    );
    assert.deepEqual(
      ovC2Locator.gridArea,
      { x: 220, y: 30, width: 150, height: 70 },
      author,
    );
    assert.ok(
      ovC2.x + ovC2.width > containerGrid.box!.x + containerGrid.box!.width,
      author,
    );

    const tallItemLocator = s3.get("item-overflow-grid").get("tall-item");
    const tallItem = tallItemLocator.box!;
    assert.deepEqual(
      { width: tallItem.width, height: tallItem.height },
      { width: 200, height: 110 },
      author,
    );
    assert.deepEqual(
      tallItemLocator.bounds,
      { x: tallItem.x, y: tallItem.y, width: 200, height: 110 },
      author,
    );
    assert.deepEqual(
      {
        width: tallItemLocator.gridArea?.width,
        height: tallItemLocator.gridArea?.height,
      },
      { width: 160, height: 80 },
      author,
    );
    const nativeTallItem = validation.slides[2]?.objects.find(
      (o) => o.boxEmu.width === 200 * 9525 && o.boxEmu.height === 110 * 9525,
    );
    assert.ok(nativeTallItem !== undefined, author);

    // Page 4: Definite-height auto row default stretch & alignContent: "space-between".
    const page4 = preview.pages[3]!;
    assert.deepEqual(page4.errors, [], author);
    assert.ok(page4.png !== undefined, author);

    const s4 = resolution.slide("grid-auto-stretch-and-align-content");
    const stretchCard1 = s4
      .get("stretch-cards-grid")
      .get("stretch-card-1").box!;
    const stretchCard2 = s4
      .get("stretch-cards-grid")
      .get("stretch-card-2").box!;
    assert.equal(stretchCard1.height, 300, author);
    assert.equal(stretchCard2.height, 300, author);

    const acRow1 = s4.get("align-content-grid").get("ac-row-1").box!;
    const acRow2 = s4.get("align-content-grid").get("ac-row-2").box!;
    // Slide padding top 20 + grid padding top 10 = 30; grid bottom 340 - padding 10 - row2 40 = 290.
    assert.equal(acRow1.y, 30, author);
    assert.equal(acRow2.y, 290, author);
  },
};

export const layoutGridRejectionCases: readonly LayoutRejectionCase[] = [
  {
    id: "grid-template-columns-on-block-container",
    expectedCode: "invalid-structure",
    expectedPathSubstring: "box[bad-grid-prop]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(Box, {
            id: "bad-grid-prop",
            style: { gridTemplateColumns: "1fr 1fr" },
          }),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "bad-grid-prop",
            style: { gridTemplateColumns: "1fr 1fr" },
          }),
        ),
      );
    },
  },
  {
    id: "grid-auto-rows-unsupported-track",
    expectedCode: "invalid-style",
    expectedPathSubstring: "box[bad-auto-rows]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(Box, {
            id: "bad-auto-rows",
            style: { display: "grid", gridAutoRows: "fit-content(100px)" },
          }),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "bad-auto-rows",
            style: { display: "grid", gridAutoRows: "fit-content(100px)" },
          }),
        ),
      );
    },
  },
  {
    id: "grid-invalid-placement-zero",
    expectedCode: "invalid-style",
    expectedPathSubstring: "shape[bad-col]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(
            Box,
            {
              id: "grid",
              style: { display: "grid", gridTemplateColumns: "1fr" },
            },
            createElement(Shape, {
              id: "bad-col",
              style: { width: 40, height: 40, gridColumn: 0 },
            }),
          ),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "grid",
            style: { display: "grid", gridTemplateColumns: "1fr" },
          }).append(
            shape({
              id: "bad-col",
              style: { width: 40, height: 40, gridColumn: 0 },
            }),
          ),
        ),
      );
    },
  },
  {
    id: "grid-container-baseline-unsupported",
    expectedCode: "invalid-style",
    expectedPathSubstring: "box[grid-baseline]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(Box, {
            id: "grid-baseline",
            style: { display: "grid", alignItems: "baseline" },
          }),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "grid-baseline",
            style: { display: "grid", alignItems: "baseline" },
          }),
        ),
      );
    },
  },
  {
    id: "grid-item-baseline-unsupported",
    expectedCode: "invalid-style",
    expectedPathSubstring: "shape[item-baseline]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(
            Box,
            {
              id: "grid",
              style: { display: "grid", gridTemplateColumns: "1fr" },
            },
            createElement(Shape, {
              id: "item-baseline",
              style: { width: 40, height: 20, alignSelf: "baseline" },
            }),
          ),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "grid",
            style: { display: "grid", gridTemplateColumns: "1fr" },
          }).append(
            shape({
              id: "item-baseline",
              style: { width: 40, height: 20, alignSelf: "baseline" },
            }),
          ),
        ),
      );
    },
  },
  {
    id: "grid-absolute-item-placement-unsupported",
    expectedCode: "invalid-style",
    expectedPathSubstring: "shape[abs-placed]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(
            Box,
            {
              id: "grid",
              style: { display: "grid", width: 200, height: 100 },
            },
            createElement(Shape, {
              id: "abs-placed",
              style: {
                width: 40,
                height: 20,
                position: "absolute",
                gridColumn: 1,
              },
            }),
          ),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "grid",
            style: { display: "grid", width: 200, height: 100 },
          }).append(
            shape({
              id: "abs-placed",
              style: {
                width: 40,
                height: 20,
                position: "absolute",
                gridColumn: 1,
              },
            }),
          ),
        ),
      );
    },
  },
  {
    id: "grid-invalid-justify-items",
    expectedCode: "invalid-style",
    expectedPathSubstring: "box[bad-justify]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(Box, {
            id: "bad-justify",
            style: {
              display: "grid",
              justifyItems: "space-between" as unknown as "start",
            },
          }),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "bad-justify",
            style: {
              display: "grid",
              justifyItems: "space-between" as unknown as "start",
            },
          }),
        ),
      );
    },
  },
  {
    id: "grid-mismatched-track-parentheses",
    expectedCode: "invalid-style",
    expectedPathSubstring: "box[bad-parens]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(Box, {
            id: "bad-parens",
            style: {
              display: "grid",
              gridTemplateColumns: "repeat(2, 1fr",
            },
          }),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "bad-parens",
            style: {
              display: "grid",
              gridTemplateColumns: "repeat(2, 1fr",
            },
          }),
        ),
      );
    },
  },
  {
    id: "align-content-on-block-container",
    expectedCode: "invalid-structure",
    expectedPathSubstring: "box[bad-align-content-block]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(Box, {
            id: "bad-align-content-block",
            style: { alignContent: "center" },
          }),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "bad-align-content-block",
            style: { alignContent: "center" },
          }),
        ),
      );
    },
  },
  {
    id: "grid-invalid-align-content",
    expectedCode: "invalid-style",
    expectedPathSubstring: "box[bad-align-content-val]",
    jsx() {
      return createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(Box, {
            id: "bad-align-content-val",
            style: {
              display: "grid",
              alignContent: "baseline" as unknown as "center",
            },
          }),
        ),
      );
    },
    document() {
      return deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          box({
            id: "bad-align-content-val",
            style: {
              display: "grid",
              alignContent: "baseline" as unknown as "center",
            },
          }),
        ),
      );
    },
  },
];
