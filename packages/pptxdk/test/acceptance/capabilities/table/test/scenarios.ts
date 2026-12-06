import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { resolve } from "@officedk/pptxdk";
import { font } from "@officedk/pptxdk";
import { CommonNode } from "@officedk/pptxdk";
import { paintPng } from "@officedk/pptxdk/node";
import {
  cell,
  deck,
  paragraph,
  row,
  slide,
  slideNumber,
  span,
  table,
} from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";
import { createElement } from "react";
import { expect } from "vitest";

import { decodePng } from "../../../../helpers/png.ts";
import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Cell, Row, Table } from "../../../adapters.ts";
import { P, SlideNumber, Span } from "../../../adapters.ts";
import { Deck, Slide } from "../../../adapters.ts";
import { stripVariableFontTables } from "../../../sfnt-test-helpers.ts";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
  {
    weight: 700,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-700-Bold.ttf", import.meta.url),
    ),
  },
]);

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

const arabicFont = font("Noto Naskh Arabic", [
  {
    weight: 400,
    data: stripVariableFontTables(
      readFileSync(
        new URL(
          "../../../../assets/fonts/NotoNaskhArabic.ttf",
          import.meta.url,
        ),
      ),
    ),
  },
]);

const wrappingCopy =
  "Shared layout wraps long text cleanly inside constrained table cells.";

export const tablePositiveScenario: CapabilityScenario = {
  id: "table-layout-and-preview",
  capability: "table",
  description:
    "Dual-author Table scenario covering px/auto/fr columns, rowSpan/colSpan merges, fills, solid borders, rich text with slide number, and constrained-width wrapping increasing row height.",
  visualCheckpoints: [
    "Page 1 (tracks-merges-and-fills): light slate #F8FAFC canvas; 3x3 table with dark navy #1E293B colSpan=2 header ('Q1 Plan Overview', bold white centered) and dark slate #334155 top-right cell ('第 1 页', right-aligned); left rowSpan=2 blue #EFF6FF cell ('Pro / Tier', bold blue middle-aligned) with 2px #3B82F6 solid border; 'Auto Width' and '$49 / seat' cells in row 2; 'Summary' and amber #FEF3C7 'Includes SSO & audit' cell in row 3.",
    "Page 2 (wrapping-and-width-constraint): white canvas; left green #ECFDF5 table (270px wide) wraps copy into fewer lines with shorter row height; right red-tinted #FEF2F2 table (130px wide) wraps identical copy into visibly more lines with noticeably taller row height.",
  ],
  nativeCheckpoints: [
    "Open exported PPTX in PowerPoint/WPS and verify both slides contain native editable <p:graphicFrame><a:tbl> tables preserving merges (gridSpan/rowSpan), cell fills, solid borders, and matching column widths/row heights.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "tracks-merges-and-fills", style: { background: "#F8FAFC" } },
        createElement(
          Table,
          {
            id: "pricing-table",
            columns: [130, "auto", "1fr"],
            style: {
              position: "absolute",
              left: 32,
              top: 36,
              width: 576,
              fontFamily: jostFont,
              fontSize: 15,
              color: "#0F172A",
            },
          },
          createElement(
            Row,
            {
              id: "header",
              style: {
                height: 46,
                background: "#1E293B",
                color: "#FFFFFF",
              },
            },
            createElement(
              Cell,
              {
                id: "title-span",
                colSpan: 2,
                style: {
                  fontWeight: "bold",
                  padding: [6, 10],
                  border: { color: "#0F172A", width: 2, style: "solid" },
                },
              },
              createElement(
                P,
                { style: { align: "center" } },
                "Q1 Plan Overview",
              ),
            ),
            createElement(
              Cell,
              {
                id: "page-badge",
                style: {
                  fontFamily: notoFont,
                  background: "#334155",
                  color: "#E2E8F0",
                  padding: [6, 10],
                  border: { color: "#0F172A", width: 2 },
                },
              },
              createElement(
                P,
                { style: { align: "right" } },
                "第 ",
                createElement(SlideNumber, null),
                " 页",
              ),
            ),
          ),
          createElement(
            Row,
            { id: "tier-pro", style: { background: "#FFFFFF" } },
            createElement(
              Cell,
              {
                id: "tier-name",
                rowSpan: 2,
                style: {
                  background: "#EFF6FF",
                  color: "#1D4ED8",
                  fontWeight: "bold",
                  verticalAlign: "middle",
                  padding: [6, 10],
                  border: { color: "#3B82F6", width: 2 },
                },
              },
              createElement(P, { style: { align: "center" } }, "Pro\nTier"),
            ),
            createElement(
              Cell,
              {
                id: "pro-metric",
                style: {
                  padding: [6, 10],
                  border: { color: "#CBD5E1", width: 1 },
                },
              },
              "Auto Width",
            ),
            createElement(
              Cell,
              {
                id: "pro-price",
                style: {
                  background: "#F1F5F9",
                  verticalAlign: "bottom",
                  padding: [6, 10],
                  border: { color: "#CBD5E1", width: 1 },
                },
              },
              createElement(
                P,
                { style: { align: "right" } },
                createElement(
                  Span,
                  { style: { fontWeight: "bold", color: "#047857" } },
                  "$49",
                ),
                " / seat",
              ),
            ),
          ),
          createElement(
            Row,
            { id: "tier-notes", style: { background: "#FFFFFF" } },
            createElement(
              Cell,
              {
                id: "notes-label",
                style: {
                  padding: [6, 10],
                  border: { color: "#CBD5E1", width: 1 },
                },
              },
              "Summary",
            ),
            createElement(
              Cell,
              {
                id: "notes-detail",
                style: {
                  background: "#FEF3C7",
                  color: "#92400E",
                  verticalAlign: "top",
                  padding: [6, 10],
                  border: { color: "#D97706", width: 1 },
                },
              },
              "Includes SSO & audit",
            ),
          ),
        ),
      ),
      createElement(
        Slide,
        {
          id: "wrapping-and-width-constraint",
          style: { background: "#FFFFFF" },
        },
        createElement(
          Table,
          {
            id: "wide-table",
            columns: [270],
            style: {
              position: "absolute",
              left: 28,
              top: 44,
              fontFamily: jostFont,
              fontSize: 15,
              color: "#065F46",
            },
          },
          createElement(
            Row,
            { id: "wide-row" },
            createElement(
              Cell,
              {
                id: "wide-cell",
                style: {
                  padding: [10, 12],
                  background: "#ECFDF5",
                  border: { color: "#10B981", width: 2 },
                },
              },
              wrappingCopy,
            ),
          ),
        ),
        createElement(
          Table,
          {
            id: "narrow-table",
            columns: [130],
            style: {
              position: "absolute",
              left: 332,
              top: 44,
              fontFamily: jostFont,
              fontSize: 15,
              color: "#991B1B",
            },
          },
          createElement(
            Row,
            { id: "narrow-row" },
            createElement(
              Cell,
              {
                id: "narrow-cell",
                style: {
                  padding: [10, 12],
                  background: "#FEF2F2",
                  border: { color: "#EF4444", width: 2 },
                },
              },
              wrappingCopy,
            ),
          ),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({
        id: "tracks-merges-and-fills",
        style: { background: "#F8FAFC" },
      }).append(
        table({
          id: "pricing-table",
          columns: [130, "auto", "1fr"],
          style: {
            position: "absolute",
            left: 32,
            top: 36,
            width: 576,
            fontFamily: jostFont,
            fontSize: 15,
            color: "#0F172A",
          },
        }).append(
          row({
            id: "header",
            style: { height: 46, background: "#1E293B", color: "#FFFFFF" },
          }).append(
            cell(
              paragraph("Q1 Plan Overview", { style: { align: "center" } }),
              {
                id: "title-span",
                colSpan: 2,
                style: {
                  fontWeight: "bold",
                  padding: [6, 10],
                  border: { color: "#0F172A", width: 2, style: "solid" },
                },
              },
            ),
            cell(
              paragraph(["第 ", slideNumber(), " 页"], {
                style: { align: "right" },
              }),
              {
                id: "page-badge",
                style: {
                  fontFamily: notoFont,
                  background: "#334155",
                  color: "#E2E8F0",
                  padding: [6, 10],
                  border: { color: "#0F172A", width: 2 },
                },
              },
            ),
          ),
          row({ id: "tier-pro", style: { background: "#FFFFFF" } }).append(
            cell(paragraph("Pro\nTier", { style: { align: "center" } }), {
              id: "tier-name",
              rowSpan: 2,
              style: {
                background: "#EFF6FF",
                color: "#1D4ED8",
                fontWeight: "bold",
                verticalAlign: "middle",
                padding: [6, 10],
                border: { color: "#3B82F6", width: 2 },
              },
            }),
            cell("Auto Width", {
              id: "pro-metric",
              style: {
                padding: [6, 10],
                border: { color: "#CBD5E1", width: 1 },
              },
            }),
            cell(
              paragraph(
                [
                  span("$49", {
                    style: { fontWeight: "bold", color: "#047857" },
                  }),
                  " / seat",
                ],
                { style: { align: "right" } },
              ),
              {
                id: "pro-price",
                style: {
                  background: "#F1F5F9",
                  verticalAlign: "bottom",
                  padding: [6, 10],
                  border: { color: "#CBD5E1", width: 1 },
                },
              },
            ),
          ),
          row({
            id: "tier-notes",
            style: { background: "#FFFFFF" },
          }).append(
            cell("Summary", {
              id: "notes-label",
              style: {
                padding: [6, 10],
                border: { color: "#CBD5E1", width: 1 },
              },
            }),
            cell("Includes SSO & audit", {
              id: "notes-detail",
              style: {
                background: "#FEF3C7",
                color: "#92400E",
                verticalAlign: "top",
                padding: [6, 10],
                border: { color: "#D97706", width: 1 },
              },
            }),
          ),
        ),
      ),
      slide({
        id: "wrapping-and-width-constraint",
        style: { background: "#FFFFFF" },
      }).append(
        table({
          id: "wide-table",
          columns: [270],
          style: {
            position: "absolute",
            left: 28,
            top: 44,
            fontFamily: jostFont,
            fontSize: 15,
            color: "#065F46",
          },
        }).append(
          row({ id: "wide-row" }).append(
            cell(wrappingCopy, {
              id: "wide-cell",
              style: {
                padding: [10, 12],
                background: "#ECFDF5",
                border: { color: "#10B981", width: 2 },
              },
            }),
          ),
        ),
        table({
          id: "narrow-table",
          columns: [130],
          style: {
            position: "absolute",
            left: 332,
            top: 44,
            fontFamily: jostFont,
            fontSize: 15,
            color: "#991B1B",
          },
        }).append(
          row({ id: "narrow-row" }).append(
            cell(wrappingCopy, {
              id: "narrow-cell",
              style: {
                padding: [10, 12],
                background: "#FEF2F2",
                border: { color: "#EF4444", width: 2 },
              },
            }),
          ),
        ),
      ),
    );
  },
  async assertNative({ stage, openEditableDocument }) {
    if (stage !== "roundtrip" || openEditableDocument === undefined) return;
    const editable = await openEditableDocument();
    const findTable = (root: CommonNode): CommonNode | undefined => {
      if (root.type === "table") return root;
      for (const child of root.children) {
        if (child instanceof CommonNode) {
          const found = findTable(child);
          if (found !== undefined) return found;
        }
      }
      return undefined;
    };
    const tableNode = findTable(editable.document);
    assert.ok(tableNode !== undefined);
    const rows = tableNode.children.filter(
      (child): child is CommonNode => child instanceof CommonNode,
    );
    const targetCell = rows[1]?.children[1];
    assert.ok(targetCell instanceof CommonNode);
    (targetCell as unknown as { content(value: string): void }).content(
      "Edited Metric",
    );
    const editedResolution = await resolve(editable.document, {
      fonts: [jostFont, notoFont],
    });
    const editedTable = editedResolution.report.slides[0]?.objects[0]?.table;
    assert.equal(
      editedTable?.cells.find((cell) => cell.row === 1 && cell.column === 1)
        ?.text,
      "Edited Metric",
    );
    assert.equal(
      editedTable?.cells.find((cell) => cell.row === 0 && cell.column === 0)
        ?.text,
      "Q1 Plan Overview",
    );
    assert.deepEqual(editedTable?.merges, [
      { row: 0, column: 0, rowSpan: 1, colSpan: 2 },
      { row: 1, column: 0, rowSpan: 2, colSpan: 1 },
    ]);
  },
  async assert({ author, resolution, preview, validation }) {
    assert.equal(preview.pages.length, 2, author);
    assert.deepEqual(preview.pages[0]?.errors, [], author);
    assert.deepEqual(preview.pages[1]?.errors, [], author);

    const p1 = preview.pages[0];
    const p2 = preview.pages[1];
    expect(p1.svg).toContain("<path");
    expect(p2.svg).toContain("<path");

    // Verify native PPTX table structure via independent validation reader.
    const fileTable1 = validation.slides[0]?.objects[0];
    assert.equal(fileTable1?.kind, "table", author);
    assert.deepEqual(
      fileTable1?.table?.merges,
      [
        { row: 0, column: 0, rowSpan: 1, colSpan: 2 },
        { row: 1, column: 0, rowSpan: 2, colSpan: 1 },
      ],
      author,
    );
    assert.deepEqual(
      fileTable1?.table?.cells,
      [
        ["Q1 Plan Overview", "", "第 1 页"],
        ["Pro\nTier", "Auto Width", "$49 / seat"],
        ["", "Summary", "Includes SSO & audit"],
      ],
      author,
    );

    // Verify sub-part locators match formal table layout geometry.
    const pricingLocator = resolution
      .slide("tracks-merges-and-fills")
      .get("pricing-table");
    const headerSpanBox = pricingLocator.get("header").get("title-span").box!;
    const tierSpanBox = pricingLocator.get("tier-pro").get("tier-name").box!;
    const notesDetailBox = pricingLocator
      .get("tier-notes")
      .get("notes-detail").box!;

    const reportTable1 = pricingLocator.objects[0]?.table;
    assert.ok(reportTable1 !== undefined, author);
    assert.equal(
      headerSpanBox.width,
      reportTable1.columns[0]! + reportTable1.columns[1]!,
      author,
    );
    assert.equal(headerSpanBox.height, 46, author);
    assert.equal(
      tierSpanBox.height,
      reportTable1.rows[1]!.height + reportTable1.rows[2]!.height,
      author,
    );
    assert.equal(notesDetailBox.width, reportTable1.columns[2], author);

    // Sample rendered PNG pixels inside header navy cell and amber detail cell.
    const pngResult = await paintPng(resolution);
    const png1 = decodePng(pngResult.pages[0]!.png!);
    const headerSample =
      (Math.round(headerSpanBox.y + 5) * png1.width +
        Math.round(headerSpanBox.x + 8)) *
      4;
    assert.deepEqual(
      [...png1.data.subarray(headerSample, headerSample + 4)],
      [0x1e, 0x29, 0x3b, 255],
      author,
    );
    const amberSample =
      (Math.round(notesDetailBox.y + notesDetailBox.height - 4) * png1.width +
        Math.round(notesDetailBox.x + notesDetailBox.width - 6)) *
      4;
    assert.deepEqual(
      [...png1.data.subarray(amberSample, amberSample + 4)],
      [0xfe, 0xf3, 0xc7, 255],
      author,
    );

    // Page 2: constrained narrow column causes wrapping and noticeably taller row height.
    const slide2Locator = resolution.slide("wrapping-and-width-constraint");
    const wideBox = slide2Locator
      .get("wide-table")
      .get("wide-row")
      .get("wide-cell").box!;
    const narrowBox = slide2Locator
      .get("narrow-table")
      .get("narrow-row")
      .get("narrow-cell").box!;
    assert.equal(wideBox.width, 270, author);
    assert.equal(narrowBox.width, 130, author);
    assert.ok(
      narrowBox.height > wideBox.height * 1.5,
      `${author}: expected narrow wrapped row height (${narrowBox.height}) > 1.5x wide height (${wideBox.height})`,
    );

    const fileWide = validation.slides[1]?.objects[0]?.table;
    const fileNarrow = validation.slides[1]?.objects[1]?.table;
    assert.equal(fileWide?.columnWidthsEmu[0], 270 * 9525, author);
    assert.equal(fileNarrow?.columnWidthsEmu[0], 130 * 9525, author);
    assert.ok(
      (fileNarrow?.rowHeightsEmu[0] ?? 0) > (fileWide?.rowHeightsEmu[0] ?? 0),
      author,
    );
  },
};

export const tableRichTextBordersAndOversetScenario: CapabilityScenario = {
  id: "table-rich-text-borders-and-overset",
  capability: "table",
  description:
    "Dual-author Table scenario covering dashed/dotted borders, multiscript/BiDi, justify, bullet & numbered lists, underline/line-through, textShadow, letterSpacing, slideNumber, and fixed-height overset clipping with measured textMetrics.fits === false and zero preview errors.",
  visualCheckpoints: [
    "Page 1 (borders-and-rich-text): white canvas; 3-column table with dashed border cell (underline, letterSpacing, bullet & numbered lists), dotted border cell (line-through, textShadow, justify), and solid border Arabic RTL cell.",
    "Page 2 (overset-cell-clipping): white canvas; fixed-height (24px) row with 4 lines of red text clipped cleanly to cell bounds so pixels below the cell remain pure white.",
  ],
  nativeCheckpoints: [
    "Open exported PPTX and verify native <a:prstDash val='dash'/'sysDot'/> borders, rich text formatting, and preserved overset cell text with textMetrics.fits === false.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "borders-and-rich-text", style: { background: "#FFFFFF" } },
        createElement(
          Table,
          {
            id: "rich-tbl",
            columns: [200, 200, 170],
            style: {
              position: "absolute",
              left: 24,
              top: 28,
              fontFamily: jostFont,
              fontSize: 13,
              color: "#0F172A",
            },
          },
          createElement(
            Row,
            { id: "rich-row" },
            createElement(
              Cell,
              {
                id: "dashed-list-cell",
                style: {
                  padding: 8,
                  background: "#F8FAFC",
                  border: { color: "#1E293B", width: 2, style: "dashed" },
                },
              },
              createElement(
                P,
                {
                  style: {
                    textDecoration: "underline",
                    letterSpacing: 1.5,
                  },
                },
                "Page ",
                createElement(SlideNumber, null),
                " Dashed",
              ),
              createElement(
                P,
                { style: { list: { type: "bullet" } } },
                "Bullet alpha",
              ),
              createElement(
                P,
                { style: { list: { type: "number", startAt: 2 } } },
                "Number two",
              ),
            ),
            createElement(
              Cell,
              {
                id: "dotted-shadow-cell",
                style: {
                  padding: 8,
                  background: "#EFF6FF",
                  border: { color: "#2563EB", width: 2, style: "dotted" },
                },
              },
              createElement(
                P,
                {
                  style: {
                    textDecoration: "line-through",
                    textShadow: {
                      color: "#000000",
                      blur: 2,
                      distance: 2,
                      angle: 45,
                    },
                  },
                },
                "Strike Shadow",
              ),
              createElement(
                P,
                { style: { align: "justify" } },
                "Justified multi-word copy across cell box width",
              ),
            ),
            createElement(
              Cell,
              {
                id: "bidi-cell",
                style: {
                  fontFamily: arabicFont,
                  padding: 8,
                  border: { color: "#0F766E", width: 1, style: "solid" },
                },
              },
              "مرحبا بالعالم",
            ),
          ),
          createElement(
            Row,
            { id: "shorthand-row" },
            createElement(
              Cell,
              {
                id: "quad-padding-cell",
                style: {
                  padding: [4, 8, 6, 10],
                  border: { color: "#334155" },
                },
              },
              "4-tuple pad + border color only",
            ),
            createElement(
              Cell,
              {
                id: "width-only-border-cell",
                style: {
                  padding: 6,
                  border: { color: "#000000", width: 2 },
                },
              },
              "border width 2",
            ),
            createElement(
              Cell,
              {
                id: "plain-cell",
                style: { padding: 6 },
              },
              "Plain",
            ),
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "overset-cell-clipping", style: { background: "#FFFFFF" } },
        createElement(
          Table,
          {
            id: "overset-tbl",
            columns: [180],
            style: {
              position: "absolute",
              left: 32,
              top: 36,
              fontFamily: jostFont,
              fontSize: 15,
              color: "#DC2626",
            },
          },
          createElement(
            Row,
            { id: "fixed-row", style: { height: 24 } },
            createElement(
              Cell,
              {
                id: "overset-cell",
                style: {
                  padding: 2,
                  border: { color: "#0F172A", width: 1 },
                },
              },
              "OVERFLOW_1\nOVERFLOW_2\nOVERFLOW_3\nOVERFLOW_4",
            ),
          ),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({
        id: "borders-and-rich-text",
        style: { background: "#FFFFFF" },
      }).append(
        table({
          id: "rich-tbl",
          columns: [200, 200, 170],
          style: {
            position: "absolute",
            left: 24,
            top: 28,
            fontFamily: jostFont,
            fontSize: 13,
            color: "#0F172A",
          },
        }).append(
          row({ id: "rich-row" }).append(
            cell(
              [
                paragraph(["Page ", slideNumber(), " Dashed"], {
                  style: {
                    textDecoration: "underline",
                    letterSpacing: 1.5,
                  },
                }),
                paragraph("Bullet alpha", {
                  style: { list: { type: "bullet" } },
                }),
                paragraph("Number two", {
                  style: { list: { type: "number", startAt: 2 } },
                }),
              ],
              {
                id: "dashed-list-cell",
                style: {
                  padding: 8,
                  background: "#F8FAFC",
                  border: { color: "#1E293B", width: 2, style: "dashed" },
                },
              },
            ),
            cell(
              [
                paragraph("Strike Shadow", {
                  style: {
                    textDecoration: "line-through",
                    textShadow: {
                      color: "#000000",
                      blur: 2,
                      distance: 2,
                      angle: 45,
                    },
                  },
                }),
                paragraph("Justified multi-word copy across cell box width", {
                  style: { align: "justify" },
                }),
              ],
              {
                id: "dotted-shadow-cell",
                style: {
                  padding: 8,
                  background: "#EFF6FF",
                  border: { color: "#2563EB", width: 2, style: "dotted" },
                },
              },
            ),
            cell("مرحبا بالعالم", {
              id: "bidi-cell",
              style: {
                fontFamily: arabicFont,
                padding: 8,
                border: { color: "#0F766E", width: 1, style: "solid" },
              },
            }),
          ),
          row({ id: "shorthand-row" }).append(
            cell("4-tuple pad + border color only", {
              id: "quad-padding-cell",
              style: {
                padding: [4, 8, 6, 10],
                border: { color: "#334155" },
              },
            }),
            cell("border width 2", {
              id: "width-only-border-cell",
              style: {
                padding: 6,
                border: { color: "#000000", width: 2 },
              },
            }),
            cell("Plain", {
              id: "plain-cell",
              style: { padding: 6 },
            }),
          ),
        ),
      ),
      slide({
        id: "overset-cell-clipping",
        style: { background: "#FFFFFF" },
      }).append(
        table({
          id: "overset-tbl",
          columns: [180],
          style: {
            position: "absolute",
            left: 32,
            top: 36,
            fontFamily: jostFont,
            fontSize: 15,
            color: "#DC2626",
          },
        }).append(
          row({ id: "fixed-row", style: { height: 24 } }).append(
            cell("OVERFLOW_1\nOVERFLOW_2\nOVERFLOW_3\nOVERFLOW_4", {
              id: "overset-cell",
              style: {
                padding: 2,
                border: { color: "#0F172A", width: 1 },
              },
            }),
          ),
        ),
      ),
    );
  },
  async assert({ author, resolution, pptx, preview }) {
    assert.equal(preview.pages.length, 2, author);
    assert.deepEqual(preview.pages[0]?.errors, [], author);
    assert.deepEqual(preview.pages[1]?.errors, [], author);

    const oversetMetrics = resolution
      .slide("overset-cell-clipping")
      .get("overset-tbl")
      .get("fixed-row")
      .get("overset-cell").textMetrics;
    assert.equal(oversetMetrics?.status, "measured", author);
    assert.equal(oversetMetrics.fits, false, author);
    assert.ok(
      oversetMetrics.content.height > oversetMetrics.available.height,
      author,
    );

    const p1 = preview.pages[0];
    expect(p1.svg).toContain('stroke-dasharray="8 6"');
    expect(p1.svg).toContain('stroke-dasharray="2 4"');
    expect(p1.svg).toContain("<feDropShadow");

    const zip = unzipSync(pptx);
    const slide1Xml = strFromU8(zip["ppt/slides/slide1.xml"]!);
    assert.match(slide1Xml, /<a:prstDash val="dash"\/>/u, author);
    assert.match(slide1Xml, /<a:prstDash val="sysDot"\/>/u, author);

    const p2 = preview.pages[1];
    expect(p2.svg).toContain("<clipPath");
    const pngResult = await paintPng(resolution);
    const png2 = decodePng(pngResult.pages[1]!.png!);
    // Below fixed row (y=36, height=24 => bottom=60): pixels at y=74 remain pure white.
    for (let x = 40; x <= 190; x += 20) {
      const offset = (74 * png2.width + x) * 4;
      assert.deepEqual(
        [...png2.data.subarray(offset, offset + 4)],
        [255, 255, 255, 255],
        author,
      );
    }
  },
};

export const tableRejectionScenario: CapabilityScenario = {
  id: "table-preview-rejections",
  capability: "table",
  kind: "rejection",
  description:
    "Dual-author Table rejection scenario verifying per-page error isolation strictly for cell missing-glyph and unmeasured font resources while valid sibling pages (with dashed borders & overset clipping) render.",
  visualCheckpoints: [
    "Pages 1-2 fail preview (no PNG) with located cell-level font/glyph error diagnostics.",
    "Page 3 (valid-table-sibling): renders clean 2-column table with dashed border and #EFF6FF header fill.",
  ],
  nativeCheckpoints: [
    "Verify exported PPTX remains schema-valid with all native tables intact.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 480, height: 270 },
      createElement(
        Slide,
        { id: "missing-glyph-cell-page" },
        createElement(
          Table,
          {
            id: "bad-text-tbl",
            columns: [140],
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              fontFamily: jostFont,
              fontSize: 14,
            },
          },
          createElement(
            Row,
            { id: "r1", style: { height: 28 } },
            createElement(Cell, { id: "missing-glyph-cell" }, "汉"),
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "unsupported-font-cell-page" },
        createElement(
          Table,
          {
            id: "bad-font-tbl",
            columns: [140],
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              fontFamily: "Aptos",
              fontSize: 14,
            },
          },
          createElement(
            Row,
            { id: "r1", style: { height: 28 } },
            createElement(Cell, { id: "unmeasured-font-cell" }, "No Font Data"),
          ),
        ),
      ),
      createElement(
        Slide,
        { id: "valid-table-sibling" },
        createElement(
          Table,
          {
            id: "ok-tbl",
            columns: [120, 120],
            style: {
              position: "absolute",
              left: 24,
              top: 40,
              fontFamily: jostFont,
              fontSize: 15,
            },
          },
          createElement(
            Row,
            { id: "r1" },
            createElement(
              Cell,
              {
                style: {
                  background: "#EFF6FF",
                  padding: [6, 10],
                  border: { color: "#2563EB", width: 2, style: "dashed" },
                },
              },
              "Valid",
            ),
            createElement(
              Cell,
              {
                style: {
                  padding: [6, 10],
                  border: { color: "#2563EB", width: 2 },
                },
              },
              "Sibling",
            ),
          ),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 480, height: 270 }).append(
      slide({ id: "missing-glyph-cell-page" }).append(
        table({
          id: "bad-text-tbl",
          columns: [140],
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            fontFamily: jostFont,
            fontSize: 14,
          },
        }).append(
          row({ id: "r1", style: { height: 28 } }).append(
            cell("汉", {
              id: "missing-glyph-cell",
            }),
          ),
        ),
      ),
      slide({ id: "unsupported-font-cell-page" }).append(
        table({
          id: "bad-font-tbl",
          columns: [140],
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            fontFamily: "Aptos",
            fontSize: 14,
          },
        }).append(
          row({ id: "r1", style: { height: 28 } }).append(
            cell("No Font Data", {
              id: "unmeasured-font-cell",
            }),
          ),
        ),
      ),
      slide({ id: "valid-table-sibling" }).append(
        table({
          id: "ok-tbl",
          columns: [120, 120],
          style: {
            position: "absolute",
            left: 24,
            top: 40,
            fontFamily: jostFont,
            fontSize: 15,
          },
        }).append(
          row({ id: "r1" }).append(
            cell("Valid", {
              style: {
                background: "#EFF6FF",
                padding: [6, 10],
                border: { color: "#2563EB", width: 2, style: "dashed" },
              },
            }),
            cell("Sibling", {
              style: {
                padding: [6, 10],
                border: { color: "#2563EB", width: 2 },
              },
            }),
          ),
        ),
      ),
    );
  },
  assert({ author, preview }) {
    const expectedErrors = [
      {
        code: "preview-missing-glyph",
        pattern: /table\[bad-text-tbl\]\/row\[r1\]\/cell\[missing-glyph-cell\]/,
      },
      {
        code: "preview-missing-font",
        pattern:
          /table\[bad-font-tbl\]\/row\[r1\]\/cell\[unmeasured-font-cell\]/,
      },
    ] as const;
    expectedErrors.forEach(({ code, pattern }, index) => {
      const page = preview.pages[index]!;
      assert.equal(page.svg, undefined, `${author}: page ${index + 1}`);
      assert.equal(page.errors[0]?.code, code, author);
      assert.match(page.errors[0]?.path ?? "", pattern, author);
    });
    const validPage = preview.pages[2]!;
    assert.deepEqual(validPage.errors, [], author);
    assert.ok(validPage.svg?.includes("<svg"), author);
  },
};
