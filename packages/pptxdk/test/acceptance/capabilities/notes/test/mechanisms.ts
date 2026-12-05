import assert from "node:assert/strict";

import { CommonNode, resolve } from "@officedk/pptxdk";
import type {
  presentationSectionsMechanism,
  speakerNotesMechanism,
} from "@pptxdk/core/capabilities/notes";
import {
  deck,
  notes,
  paragraph,
  section,
  shape,
  slide,
  slideNumber,
  span,
} from "@pptxdk/core/document";
import { strFromU8, unzipSync } from "fflate";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Notes } from "../../../adapters.ts";
import { Shape } from "../../../adapters.ts";
import { P, SlideNumber, Span } from "../../../adapters.ts";
import { Deck, Section, Slide } from "../../../adapters.ts";
import type {
  ExhaustiveMechanismVerificationMap,
  MechanismVerificationEntry,
} from "../../../mechanism-verification.ts";

/** Builds a freshly ordered navigation deck so order changes cannot share mutable nodes. */
function navigationDeck(order: readonly string[]) {
  return deck({ width: 640, height: 360 }).append(
    ...order.map((id) =>
      id === "nav-source"
        ? slide({ id, name: "Section" }).append(
            shape({
              id: "nav-jump",
              link: { id: "nav-target" },
              style: {
                position: "absolute",
                left: 40,
                top: 60,
                width: 180,
                height: 60,
                background: "#0F766E",
              },
            }),
          )
        : slide({ id, ...(id === "nav-target" ? { name: "Section" } : {}) }),
    ),
  );
}

function slidesOf(document: CommonNode): readonly CommonNode[] {
  const slides: CommonNode[] = [];
  const visit = (node: CommonNode): void => {
    for (const child of node.children) {
      if (!(child instanceof CommonNode)) continue;
      if (child.kind === "slide") slides.push(child);
      else visit(child);
    }
  };
  visit(document);
  return slides;
}

export const notesAndSectionsRoundtripScenario: CapabilityScenario = {
  id: "mechanism-notes-and-sections-roundtrip",
  capability: "notes",
  description:
    "Dual-author speaker notes, slide order, hidden slide state, p14:sectionLst grouping, duplicate display names, and internal slide jumps that follow page order on roundtrip.",
  visualCheckpoints: [
    "Pages 1, 2 (hidden), 3, and the two navigation pages draw clean canvas shapes with zero speaker notes text on slide canvas.",
  ],
  nativeCheckpoints: [
    "Both initial and roundtrip PPTX retain exact slide order, p14:sectionLst membership, show='false' hidden state, formatted speaker notes, duplicate slide display names with disambiguated import ids, and slide-jump targets that still reach the intended page.",
  ],
  jsx() {
    return createElement(
      Deck,
      {
        width: 640,
        height: 360,
        notesHeaderFooter: { header: "Notes header", footer: "Notes footer" },
        handoutHeaderFooter: { footer: "Handout footer" },
      },
      createElement(
        Section,
        { name: "Opening" },
        createElement(
          Slide,
          { id: "intro-notes" },
          createElement(Shape, {
            id: "navy-card",
            style: {
              position: "absolute",
              left: 48,
              top: 48,
              width: 240,
              height: 110,
              background: "#1E3A8A",
            },
          }),
          createElement(
            Notes,
            { id: "intro-speech" },
            createElement(P, null, "Speaker cue: introduce the deck."),
            createElement(
              P,
              null,
              createElement(
                Span,
                { style: { fontWeight: "bold", color: "#D97706" } },
                "Key takeaway: ",
              ),
              "keep notes off the visible canvas.",
            ),
            createElement(
              P,
              { style: { list: { type: "bullet" }, align: "center" } },
              "Slide index ",
              createElement(SlideNumber, null),
            ),
          ),
        ),
        createElement(
          Slide,
          { id: "hidden-notes", hidden: true },
          createElement(Shape, {
            id: "hidden-card",
            style: {
              position: "absolute",
              left: 64,
              top: 64,
              width: 180,
              height: 90,
              background: "#991B1B",
            },
          }),
          createElement(
            Notes,
            { id: "hidden-speech" },
            createElement(P, null, "Hidden slide cue"),
          ),
        ),
      ),
      createElement(
        Section,
        { name: "Appendix" },
        createElement(
          Slide,
          { id: "no-notes" },
          createElement(Shape, {
            id: "indigo-oval",
            geometry: "ellipse",
            style: {
              position: "absolute",
              left: 200,
              top: 90,
              width: 240,
              height: 180,
              background: "#4338CA",
            },
          }),
        ),
      ),
      createElement(
        Section,
        { name: "Navigation" },
        createElement(
          Slide,
          { id: "nav-source", name: "Section" },
          createElement(Shape, {
            id: "nav-jump",
            link: { id: "nav-target" },
            style: {
              position: "absolute",
              left: 40,
              top: 60,
              width: 180,
              height: 60,
              background: "#0F766E",
            },
          }),
        ),
        createElement(Slide, { id: "nav-target", name: "Section" }),
      ),
    );
  },
  document() {
    return deck({
      width: 640,
      height: 360,
      notesHeaderFooter: { header: "Notes header", footer: "Notes footer" },
      handoutHeaderFooter: { footer: "Handout footer" },
    }).append(
      section({ name: "Opening" }).append(
        slide({ id: "intro-notes" }).append(
          shape({
            id: "navy-card",
            style: {
              position: "absolute",
              left: 48,
              top: 48,
              width: 240,
              height: 110,
              background: "#1E3A8A",
            },
          }),
          notes(
            [
              paragraph("Speaker cue: introduce the deck."),
              paragraph([
                span("Key takeaway: ", {
                  style: { fontWeight: "bold", color: "#D97706" },
                }),
                "keep notes off the visible canvas.",
              ]),
              paragraph(["Slide index ", slideNumber()], {
                style: { list: { type: "bullet" }, align: "center" },
              }),
            ],
            { id: "intro-speech" },
          ),
        ),
        slide({ id: "hidden-notes", hidden: true }).append(
          shape({
            id: "hidden-card",
            style: {
              position: "absolute",
              left: 64,
              top: 64,
              width: 180,
              height: 90,
              background: "#991B1B",
            },
          }),
          notes("Hidden slide cue", { id: "hidden-speech" }),
        ),
      ),
      section({ name: "Appendix" }).append(
        slide({ id: "no-notes" }).append(
          shape({
            id: "indigo-oval",
            geometry: "ellipse",
            style: {
              position: "absolute",
              left: 200,
              top: 90,
              width: 240,
              height: 180,
              background: "#4338CA",
            },
          }),
        ),
      ),
      section({ name: "Navigation" }).append(
        slide({ id: "nav-source", name: "Section" }).append(
          shape({
            id: "nav-jump",
            link: { id: "nav-target" },
            style: {
              position: "absolute",
              left: 40,
              top: 60,
              width: 180,
              height: 60,
              background: "#0F766E",
            },
          }),
        ),
        slide({ id: "nav-target", name: "Section" }),
      ),
    );
  },
  async assert({ resolution, validation }) {
    assert.equal(validation.slides.length, 5);
    assert.equal(validation.presentation.sections?.length, 3);

    // Validation disambiguates duplicate display names while keeping each page in its own section.
    assert.equal(validation.slides[3]?.id, "Section");
    assert.equal(validation.slides[4]?.id, "Section-2");
    assert.equal(validation.slides[3]?.name, "Section");
    assert.equal(validation.slides[4]?.name, "Section");
    assert.equal(validation.slides[3]?.section, "Navigation");
    assert.equal(validation.slides[4]?.section, "Navigation");

    // The jump is declared by stable author id and survives page reordering.
    assert.equal(
      resolution.report.slides[3]?.objects[0]?.link,
      "slide:nav-target",
    );
    const first = await resolve(
      navigationDeck(["nav-source", "nav-target", "nav-other"]),
    );
    const reordered = await resolve(
      navigationDeck(["nav-other", "nav-source", "nav-target"]),
    );
    assert.deepEqual(
      first.report.slides.map((page) => page.id),
      ["nav-source", "nav-target", "nav-other"],
    );
    assert.deepEqual(
      reordered.report.slides.map((page) => page.id),
      ["nav-other", "nav-source", "nav-target"],
    );
    assert.equal(first.report.slides[0]?.objects[0]?.link, "slide:nav-target");
    assert.equal(
      reordered.report.slides[1]?.objects[0]?.link,
      "slide:nav-target",
    );
  },
};

export const notesMechanismVerifications = {
  "speaker-notes": {
    scenario: notesAndSectionsRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.slides.length, 5);

      const expectedNotesText =
        "Speaker cue: introduce the deck.\nKey takeaway: keep notes off the visible canvas.\nSlide index 1";
      const notes1 = validation.slides[0]?.notes;
      assert.ok(notes1, `${stage} slide 1 notes`);
      assert.equal(notes1.text.text, expectedNotesText);
      assert.equal(notes1.text.paragraphs[0]?.runs[0]?.fontSizePt, 12);
      assert.equal(notes1.text.paragraphs[1]?.runs[0]?.bold, true);
      assert.equal(notes1.text.paragraphs[1]?.runs[0]?.color, "#D97706");
      assert.equal(notes1.text.paragraphs[2]?.alignment, "ctr");
      assert.deepEqual(notes1.text.paragraphs[2]?.list, {
        type: "bullet",
        character: "•",
      });
      assert.equal(notes1.text.paragraphs[2]?.runs[1]?.field, "slidenum");
      assert.equal(notes1.text.paragraphs[2]?.runs[1]?.text, "1");

      const notes2 = validation.slides[1]?.notes;
      assert.ok(notes2, `${stage} slide 2 notes`);
      assert.equal(notes2.text.text, "Hidden slide cue");
      assert.equal(validation.slides[2]?.notes, undefined);
      assert.equal(validation.slides[3]?.notes, undefined);
      assert.equal(validation.slides[4]?.notes, undefined);

      const parts = unzipSync(pptx);
      const slide1Xml = strFromU8(parts["ppt/slides/slide1.xml"]!);
      assert.doesNotMatch(slide1Xml, /Speaker cue|Key takeaway/u);
      assert.doesNotMatch(slide1Xml, /show="/u);
      const slide2Xml = strFromU8(parts["ppt/slides/slide2.xml"]!);
      assert.match(slide2Xml, /<p:sld [^>]*show="0"/u);
      const printBodyPr =
        '<a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"/>';
      for (const part of [
        "ppt/notesMasters/notesMaster1.xml",
        "ppt/handoutMasters/handoutMaster1.xml",
      ]) {
        const xml = strFromU8(parts[part]!);
        assert.ok(
          xml.includes(printBodyPr),
          `${stage} ${part} must write ${printBodyPr}`,
        );
        assert.doesNotMatch(xml, /<a:bodyPr\/>/u);
      }
    },
  } satisfies MechanismVerificationEntry<typeof speakerNotesMechanism>,
  "presentation-sections": {
    scenario: notesAndSectionsRoundtripScenario,
    assertNative({ stage, report, validation, importedDocument }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.deepEqual(
        validation.slides.map((s) => ({
          id: s.id,
          name: s.name,
          hidden: s.hidden ?? false,
          section: s.section,
        })),
        [
          {
            id: "intro-notes",
            name: "intro-notes",
            hidden: false,
            section: "Opening",
          },
          {
            id: "hidden-notes",
            name: "hidden-notes",
            hidden: true,
            section: "Opening",
          },
          {
            id: "no-notes",
            name: "no-notes",
            hidden: false,
            section: "Appendix",
          },
          {
            id: "Section",
            name: "Section",
            hidden: false,
            section: "Navigation",
          },
          {
            id: "Section-2",
            name: "Section",
            hidden: false,
            section: "Navigation",
          },
        ],
      );
      assert.deepEqual(
        validation.presentation.sections?.map((sec) => ({
          name: sec.name,
          slideIds: sec.slideIds,
        })),
        [
          { name: "Opening", slideIds: ["intro-notes", "hidden-notes"] },
          { name: "Appendix", slideIds: ["no-notes"] },
          { name: "Navigation", slideIds: ["Section", "Section-2"] },
        ],
      );

      // The same display name stays readable, while the jump resolves to the second page's
      // disambiguated id after roundtrip instead of silently pointing at the first page.
      assert.equal(
        report.slides[3]?.objects[0]?.link,
        stage === "initial" ? "slide:nav-target" : "slide:Section-2",
      );
      if (stage === "roundtrip") {
        assert.ok(importedDocument, "roundtrip imported document");
        const slides = slidesOf(importedDocument);
        const source = slides.find((page) => page.id === "Section");
        const target = slides.find((page) => page.id === "Section-2");
        assert.ok(
          source,
          `disambiguated source slide: ${slides.map((page) => page.id).join(",")}`,
        );
        assert.ok(
          target,
          `disambiguated target slide: ${slides.map((page) => page.id).join(",")}`,
        );
        // The first page uses the display name as its id, so only the second keeps the name prop.
        assert.equal(source.props["name"], undefined);
        assert.equal(target.props["name"], "Section");
        const jump = source.children.find(
          (child): child is CommonNode =>
            child instanceof CommonNode && child.kind === "shape",
        );
        assert.ok(jump, "imported jump shape");
        const link = jump.props["link"] as { readonly id?: string } | undefined;
        assert.equal(link?.id, "Section-2");
      }
    },
  } satisfies MechanismVerificationEntry<typeof presentationSectionsMechanism>,
} satisfies ExhaustiveMechanismVerificationMap<
  typeof speakerNotesMechanism | typeof presentationSectionsMechanism
>;
