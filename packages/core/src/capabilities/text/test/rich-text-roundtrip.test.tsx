import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";
import { describe, it } from "vitest";

import { createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  font,
  type ParagraphNode,
  type ParagraphStyle,
  type SpanNode,
  type TextStyle,
} from "#/document/document.ts";
import { createResolver } from "#/document/stages.ts";
import { emit } from "#/emit/index.ts";
import { createImporter } from "#/import/index.ts";
import { CommonNode, RichTextContainer } from "#/kernel/document.ts";

import { Notes } from "../../../../test/adapters.ts";
import { Shape } from "../../../../test/adapters.ts";
import { Cell, Row, Table } from "../../../../test/adapters.ts";
import { P, SlideNumber, Span, Text } from "../../../../test/adapters.ts";
import { Deck, Slide, expandDocument } from "../../../../test/adapters.ts";

function nodeStyle(node: CommonNode): ParagraphStyle & TextStyle {
  return node.props["style"] ?? {};
}

const resolveDocument = createResolver(documentCapabilities);
const importDocument = createImporter(documentCapabilities);

describe("Rich text, font size units, and theme font roundtrip", () => {
  it("roundtrips rich paragraphs, two distinct Spans, lists, levels, line breaks, shadows, decorations, and SlideNumber, and keeps Span 2 intact when Span 1 is edited", async () => {
    const doc = await expandDocument(
      createElement(
        Deck,
        { width: 640, height: 360 },
        createElement(
          Slide,
          { id: "rich" },
          createElement(
            Text,
            {
              id: "card",
              name: "RichCard",
              style: {
                position: "absolute",
                left: 24,
                top: 24,
                width: 420,
                height: 220,
              },
            },
            createElement(
              P,
              {
                style: {
                  align: "center",
                  lineHeight: "24pt",
                  spacingAfter: 10,
                  lang: "en-US",
                },
              },
              createElement(
                Span,
                {
                  style: {
                    fontWeight: "bold",
                    color: "#1D4ED8",
                    fontSize: "18pt",
                    letterSpacing: 2,
                    textDecoration: "underline",
                  },
                },
                "First ",
              ),
              createElement(
                Span,
                {
                  style: {
                    fontFamily: "major",
                    fontStyle: "italic",
                    color: "#DC2626",
                    fontSize: "14pt",
                    textDecoration: "line-through",
                    textTransform: "uppercase",
                    textShadow: {
                      color: "#0F172A",
                      blur: 2,
                      distance: 2,
                      angle: 45,
                    },
                  },
                },
                "second",
              ),
            ),
            createElement(
              P,
              { style: { list: { type: "bullet", character: "+", level: 1 } } },
              "Bullet\nline",
            ),
            createElement(
              P,
              {
                style: {
                  list: {
                    type: "number",
                    style: "arabicPeriod",
                    startAt: 5,
                    level: 2,
                  },
                },
              },
              "Item ",
              createElement(SlideNumber, null),
            ),
          ),
        ),
      ),
    );

    const initialEmit = await emit(await resolveDocument(doc));
    const pptxCopy = new Uint8Array(initialEmit.pptx);
    const pendingImported = importDocument(pptxCopy);
    pptxCopy.fill(0);
    const imported = await pendingImported;

    assert.deepEqual(imported.report.diagnostics, []);

    const textNode = imported.document.query
      .get("rich")
      .node.children.find(
        (child): child is RichTextContainer =>
          child instanceof RichTextContainer && child.kind === "text",
      );
    assert.ok(textNode !== undefined);
    assert.equal(textNode.children.length, 3);

    const p1 = textNode.children[0] as ParagraphNode;
    assert.ok(p1 instanceof RichTextContainer && p1.kind === "paragraph");
    assert.equal(p1.children.length, 2);

    const span1 = p1.children[0] as SpanNode;
    const span2 = p1.children[1] as SpanNode;
    assert.ok(span1 instanceof RichTextContainer && span1.kind === "span");
    assert.ok(span2 instanceof RichTextContainer && span2.kind === "span");
    assert.equal(nodeStyle(span2).fontFamily, "major");
    assert.equal(nodeStyle(span2).fontSize, "14pt");
    assert.equal(nodeStyle(span2).textDecoration, "line-through");
    assert.equal(nodeStyle(span2).textTransform, "uppercase");

    // First re-emit without edits: validate rich text fidelity independently.
    const roundtripEmit = await emit(await resolveDocument(imported.document));
    const validation = await validatePptx(roundtripEmit.pptx);
    assert.deepEqual(validation.errors, []);

    const cardObj = validation.slides[0]?.objects[0];
    assert.ok(cardObj?.text !== undefined);
    assert.equal(cardObj.text.paragraphs.length, 3);
    assert.equal(cardObj.text.paragraphs[0]?.alignment, "ctr");
    assert.equal(cardObj.text.paragraphs[0]?.lineSpacingPoints, 24);
    assert.equal(cardObj.text.paragraphs[0]?.spacingAfterPoints, 7.5);
    assert.equal(cardObj.text.paragraphs[0]?.runs.length, 2);
    assert.equal(cardObj.text.paragraphs[0]?.runs[0]?.bold, true);
    assert.equal(cardObj.text.paragraphs[0]?.runs[0]?.color, "#1D4ED8");
    assert.equal(cardObj.text.paragraphs[0]?.runs[0]?.fontSizePt, 18);
    assert.equal(cardObj.text.paragraphs[0]?.runs[1]?.italic, true);
    assert.equal(cardObj.text.paragraphs[0]?.runs[1]?.color, "#DC2626");
    assert.equal(cardObj.text.paragraphs[0]?.runs[1]?.fontSizePt, 14);
    assert.equal(
      cardObj.text.paragraphs[0]?.runs[1]?.fontFamily,
      "Aptos Display",
    );

    assert.deepEqual(cardObj.text.paragraphs[1]?.list, {
      type: "bullet",
      character: "+",
    });
    assert.equal(cardObj.text.paragraphs[1]?.text, "Bullet\nline");
    assert.deepEqual(cardObj.text.paragraphs[2]?.list, {
      type: "number",
      style: "arabicPeriod",
      startAt: 5,
    });
    assert.equal(cardObj.text.paragraphs[2]?.runs[1]?.field, "slidenum");

    const slideXml = strFromU8(
      unzipSync(roundtripEmit.pptx)["ppt/slides/slide1.xml"]!,
    );
    assert.match(slideXml, /lvl="1"/u);
    assert.match(slideXml, /lvl="2"/u);
    assert.match(slideXml, /u="sng"/u);
    assert.match(slideXml, /strike="sngStrike"/u);
    assert.match(slideXml, /cap="all"/u);
    assert.match(slideXml, /spc="150"/u);
    assert.match(slideXml, /<a:outerShdw /u);
    assert.match(slideXml, /typeface="\+mj-lt"/u);

    // Edit Span 1 only and verify Span 2 style & text stay intact.
    span1.content("Edited ");
    span1.style({ color: "#059669" });
    const editedEmit = await emit(await resolveDocument(imported.document));
    const editedValidation = await validatePptx(editedEmit.pptx);
    assert.deepEqual(editedValidation.errors, []);

    const editedRuns =
      editedValidation.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs;
    assert.equal(editedRuns?.[0]?.text, "Edited ");
    assert.equal(editedRuns?.[0]?.color, "#059669");
    assert.equal(editedRuns?.[0]?.bold, true);
    assert.equal(editedRuns?.[1]?.text, "second");
    assert.equal(editedRuns?.[1]?.italic, true);
    assert.equal(editedRuns?.[1]?.color, "#DC2626");
    assert.equal(editedRuns?.[1]?.fontSizePt, 14);
    assert.equal(editedRuns?.[1]?.fontFamily, "Aptos Display");
  });

  it("distinguishes 32pt vs 32px font sizes and minor/major/explicit/omitted font families across roundtrip", async () => {
    const doc = await expandDocument(
      createElement(
        Deck,
        { width: 640, height: 360 },
        createElement(
          Slide,
          { id: "units" },
          createElement(
            Text,
            {
              id: "sizes",
              style: {
                position: "absolute",
                left: 24,
                top: 24,
                width: 360,
                height: 180,
              },
            },
            createElement(
              P,
              null,
              createElement(
                Span,
                { style: { fontSize: "32pt", fontFamily: "minor" } },
                "32pt minor",
              ),
              createElement(
                Span,
                { style: { fontSize: "32px", fontFamily: "major" } },
                "32px major",
              ),
              createElement(
                Span,
                { style: { fontSize: 16, fontFamily: "CustomSans" } },
                "16px custom",
              ),
            ),
          ),
        ),
      ),
    );

    const initial = await emit(await resolveDocument(doc));
    const imported = await importDocument(new Uint8Array(initial.pptx));
    assert.deepEqual(imported.report.diagnostics, []);

    const pNode = imported.document.query
      .get("units")
      .node.children.find(
        (child): child is RichTextContainer =>
          child instanceof RichTextContainer && child.kind === "text",
      )?.children[0] as ParagraphNode;
    const sPt = pNode.children[0] as SpanNode;
    const sPx = pNode.children[1] as SpanNode;
    const sCustom = pNode.children[2] as SpanNode;

    assert.equal(nodeStyle(sPt).fontSize, "32pt");
    assert.equal(nodeStyle(sPt).fontFamily, "minor");
    assert.equal(nodeStyle(sPx).fontSize, "24pt");
    assert.equal(nodeStyle(sPx).fontFamily, "major");
    assert.equal(nodeStyle(sCustom).fontSize, "12pt");
    assert.equal(nodeStyle(sCustom).fontFamily, "CustomSans");

    const reemitted = await emit(await resolveDocument(imported.document));
    const validation = await validatePptx(reemitted.pptx);
    assert.deepEqual(validation.errors, []);
    const runs = validation.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs;
    assert.equal(runs?.[0]?.fontSizePt, 32);
    assert.equal(runs?.[1]?.fontSizePt, 24);
    assert.equal(runs?.[2]?.fontSizePt, 12);
    assert.equal(runs?.[2]?.fontFamily, "CustomSans");

    const slideXml = strFromU8(
      unzipSync(reemitted.pptx)["ppt/slides/slide1.xml"]!,
    );
    assert.match(slideXml, /sz="3200"/u);
    assert.match(slideXml, /sz="2400"/u);
    assert.match(slideXml, /typeface="\+mn-lt"/u);
    assert.match(slideXml, /typeface="\+mj-lt"/u);
  });

  it("imports external <a:br/>, proportional <a:spcPct/>, dirty/smtClean, omitted font slots, and baseline=30000 as Sup losslessly", async () => {
    const base = await emit(
      await resolveDocument(
        await expandDocument(
          createElement(
            Deck,
            { width: 640, height: 360 },
            createElement(
              Slide,
              { id: "ext" },
              createElement(
                Text,
                {
                  id: "t1",
                  style: {
                    position: "absolute",
                    left: 20,
                    top: 20,
                    width: 240,
                    height: 80,
                  },
                },
                "Placeholder",
              ),
            ),
          ),
        ),
      ),
    );
    const entries = unzipSync(base.pptx);
    const slideXml = strFromU8(entries["ppt/slides/slide1.xml"]!);
    const customTxBody = `<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="2000" dirty="0" smtClean="0"/><a:t>Line A</a:t></a:r><a:br/><a:r><a:rPr sz="2000" baseline="30000"/><a:t>Sup</a:t></a:r></a:p></p:txBody>`;
    entries["ppt/slides/slide1.xml"] = strToU8(
      slideXml.replace(/<p:txBody>[\s\S]*<\/p:txBody>/u, customTxBody),
    );

    const imported = await importDocument(zipSync(entries));
    assert.deepEqual(imported.report.diagnostics, []);

    const textNode = imported.document.query
      .get("ext")
      .node.children.find(
        (child): child is RichTextContainer =>
          child instanceof RichTextContainer && child.kind === "text",
      );
    assert.ok(textNode !== undefined);
    const pNode = textNode.children[0] as ParagraphNode;
    assert.equal(nodeStyle(pNode).lineHeight, "150%");
    // Omitted <a:latin> on external runs remains omitted rather than forced.
    const firstSpan = pNode.children[0] as SpanNode;
    assert.equal(nodeStyle(firstSpan).fontFamily, undefined);
    const supChild = pNode.children[2] as RichTextContainer;
    assert.equal(supChild.type, "sup");

    const rebuilt = await emit(await resolveDocument(imported.document));
    const rebuiltXml = strFromU8(
      unzipSync(rebuilt.pptx)["ppt/slides/slide1.xml"]!,
    );
    assert.match(rebuiltXml, /<a:spcPct val="150000"\/>/u);
    assert.match(rebuiltXml, /baseline="30000"/u);
    const validation = await validatePptx(rebuilt.pptx);
    assert.deepEqual(validation.errors, []);
    assert.equal(validation.slides[0]?.objects[0]?.text?.text, "Line A\nSup");
  });

  it('emits kern="100" on non-differential <a:rPr> and <a:defRPr> after sz/b/i/u/strike, omits it on <a:endParaRPr>, roundtrips cleanly, and recovers invalid @kern across Text/Shape/Table/Notes', async () => {
    const doc = await expandDocument(
      createElement(
        Deck,
        { width: 640, height: 360 },
        createElement(
          Slide,
          { id: "kern-slide" },
          createElement(
            Text,
            {
              id: "tx-full",
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 240,
                height: 60,
                fontSize: 16,
                fontWeight: "bold",
                fontStyle: "italic",
                textDecoration: "underline",
              },
            },
            "Kerned text",
          ),
          createElement(
            Text,
            {
              id: "tx-empty",
              style: {
                position: "absolute",
                left: 20,
                top: 90,
                width: 240,
                height: 40,
                fontSize: 14,
              },
            },
            "",
          ),
          createElement(
            Shape,
            {
              id: "shp-kern",
              style: {
                position: "absolute",
                left: 20,
                top: 140,
                width: 240,
                height: 50,
              },
            },
            "Shape text",
          ),
          createElement(
            Table,
            {
              id: "tbl-kern",
              columns: [200],
              style: { position: "absolute", left: 20, top: 210, width: 200 },
            },
            createElement(
              Row,
              { style: { height: 40 } },
              createElement(Cell, null, "Cell text"),
            ),
          ),
          createElement(Notes, null, "Notes text"),
        ),
      ),
    );

    const emitted = await emit(await resolveDocument(doc));
    const entries = unzipSync(emitted.pptx);
    const slideXml = strFromU8(entries["ppt/slides/slide1.xml"]!);
    const notesPath = Object.keys(entries).find((key) =>
      /^ppt\/notesSlides\/notesSlide\d+\.xml$/u.test(key),
    );
    assert.ok(notesPath !== undefined);
    const notesXml = strFromU8(entries[notesPath]!);

    assert.match(slideXml, /<a:rPr sz="1200" b="1" i="1" u="sng" kern="100">/u);
    assert.match(slideXml, /<a:defRPr sz="1050" b="0" i="0" kern="100">/u);
    assert.doesNotMatch(slideXml, /<a:endParaRPr[^>]*kern="/u);
    assert.match(notesXml, /<a:rPr [^>]*kern="100">/u);

    const imported = await importDocument(new Uint8Array(emitted.pptx));
    assert.deepEqual(imported.report.diagnostics, []);
    const codegen = createCodegen(documentCapabilities)(imported.document, {
      target: "react",
    });
    const entryCode = codegen.files[codegen.entry] as string;
    assert.doesNotMatch(entryCode, /\bkerning\b/u);

    // Inject invalid @kern values across Text, Shape, Table, and Notes and verify recovery.
    const corruptEntries = { ...entries };
    corruptEntries["ppt/slides/slide1.xml"] = strToU8(
      slideXml
        .replace(
          /<a:rPr sz="1200" b="1" i="1" u="sng" kern="100">/u,
          '<a:rPr sz="1200" b="1" i="1" u="sng" kern="-10">',
        )
        .replace(
          /<a:t xml:space="preserve">Shape text<\/a:t>/u,
          '<a:t xml:space="preserve">Shape text</a:t></a:r><a:r><a:rPr sz="1200" kern="bad"/><a:t>!</a:t>',
        )
        .replace(
          /<a:rPr ([^>]*?)kern="100"([^>]*)>((?:(?!<\/a:rPr>).)*)<\/a:rPr><a:t xml:space="preserve">Cell text<\/a:t>/u,
          '<a:rPr $1kern="500000"$2>$3</a:rPr><a:t xml:space="preserve">Cell text</a:t>',
        ),
    );
    corruptEntries[notesPath] = strToU8(
      notesXml.replace(/kern="100"/u, 'kern="-1"'),
    );
    const badImported = await importDocument(zipSync(corruptEntries));
    const kernDiags = badImported.report.diagnostics.filter(
      (d) => d.code === "invalid-xml-value" && d.attributeOrElement === "@kern",
    );
    assert.equal(kernDiags.length, 4);
    assert.ok(kernDiags.some((d) => d.location.part === notesPath));
    assert.ok(
      kernDiags.filter((d) => d.location.part === "ppt/slides/slide1.xml")
        .length === 3,
    );
    // Keep valid sibling attributes (Text 1 retains fontSize="12pt" / fontWeight="bold" / fontStyle="italic").
    const txRecovered = badImported.document.query
      .get("kern-slide")
      .node.children.find(
        (c): c is RichTextContainer =>
          c instanceof RichTextContainer && c.kind === "text",
      );
    assert.ok(txRecovered !== undefined);
    assert.equal(nodeStyle(txRecovered).fontSize, "12pt");
    assert.equal(nodeStyle(txRecovered).fontWeight, "bold");
    assert.equal(nodeStyle(txRecovered).fontStyle, "italic");
  });

  it('guards auto-width float32 and <a:ext cx> EMU rounding at odd 1/8pt boundaries while keeping wrap="square" orthogonal across roundtrip', async () => {
    const jostFont = font("Jost*", [
      {
        weight: 400,
        data: new Uint8Array(
          readFileSync(
            new URL(
              "../../../../test/assets/fonts/Jost-400-Book.ttf",
              import.meta.url,
            ),
          ),
        ),
      },
    ]);

    const doc = await expandDocument(
      createElement(
        Deck,
        { width: 640, height: 360 },
        createElement(
          Slide,
          { id: "half-emu" },
          createElement(
            Text,
            {
              id: "num-12",
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: "auto",
                height: "auto",
                fontFamily: jostFont,
                fontSize: "10.1pt",
                padding: 0,
              },
            },
            "12",
          ),
        ),
      ),
    );

    const resolution = await resolveDocument(doc);
    const num12 = resolution.slide("half-emu").get("num-12");
    assert.equal(num12.textMetrics?.status, "measured");
    assert.equal(num12.textMetrics.fits, true);
    const minWidthEmu = Math.ceil(
      num12.textMetrics.content.width * 9525 - 1e-9,
    );

    const emitted = await emit(resolution);
    const validation = await validatePptx(emitted.pptx);
    assert.deepEqual(validation.errors, []);

    const nativeObj = validation.slides[0]!.objects[0]!;
    assert.ok(
      nativeObj.boxEmu.width >= minWidthEmu,
      `Expected cx=${nativeObj.boxEmu.width} >= minWidthEmu=${minWidthEmu}`,
    );

    const slideXml = strFromU8(
      unzipSync(emitted.pptx)["ppt/slides/slide1.xml"]!,
    );
    assert.match(slideXml, /<a:bodyPr wrap="square"/u);

    const imported = await importDocument(new Uint8Array(emitted.pptx));
    assert.deepEqual(imported.report.diagnostics, []);
    const codegen = createCodegen(documentCapabilities)(imported.document, {
      target: "react",
    });
    const entryCode = codegen.files[codegen.entry] as string;
    assert.doesNotMatch(entryCode, /textWrap:\s*"nowrap"/u);
  });
});
