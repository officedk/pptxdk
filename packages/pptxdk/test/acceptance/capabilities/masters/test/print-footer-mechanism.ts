import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import type { printHeaderFooterMechanism } from "@pptxdk/core/capabilities/footer-placeholder";
import {
  deck,
  notes,
  shape,
  slide,
  type DeckProps,
} from "@pptxdk/core/document";
import { createImporter } from "@pptxdk/core/stages";
import type { ValidationResult } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Deck, Notes, Shape, Slide } from "../../../adapters.ts";
import type { MechanismVerificationEntry } from "../../../mechanism-verification.ts";

const props = {
  width: 640,
  height: 360,
  style: { lang: "en-US" },
  notesHeaderFooter: {
    header: "Presenter copy",
    dateTime: { format: "datetime3", lang: "fr-FR" },
    pageNumber: true,
    footer: false,
  },
  handoutHeaderFooter: {
    header: "Attendee copy",
    dateTime: "Edition V",
    footer: "Training material",
    pageNumber: true,
  },
} as const satisfies DeckProps;

const cardStyle = { width: 120, height: 90, background: "#324C62" } as const;

function assertPrintParts(
  validation: ValidationResult,
  pptx: Uint8Array,
): void {
  assert.deepEqual(validation.errors, []);
  const files = unzipSync(pptx);
  const xml = (part: string) => strFromU8(files[part]!);
  const presentation = xml("ppt/presentation.xml");
  assert.match(
    presentation,
    /<\/p:sldMasterIdLst><p:notesMasterIdLst>.*?<\/p:notesMasterIdLst><p:handoutMasterIdLst>.*?<\/p:handoutMasterIdLst><p:sldIdLst>/u,
  );
  assert.match(presentation, /<p:notesSz cx="7560000" cy="10692000"\/>/u);
  const notesMaster = xml("ppt/notesMasters/notesMaster1.xml");
  assert.match(notesMaster, /<p:hf hdr="1" dt="1" ftr="0" sldNum="1"\/>/u);
  assert.match(notesMaster, /Presenter copy/u);
  assert.match(
    notesMaster,
    /type="datetime3"><a:rPr lang="fr-FR"\/><a:t>2 janvier 2026<\/a:t>/u,
  );
  const handoutMaster = xml("ppt/handoutMasters/handoutMaster1.xml");
  assert.match(handoutMaster, /<p:hf hdr="1" dt="1" ftr="1" sldNum="1"\/>/u);
  assert.match(handoutMaster, /Attendee copy/u);
  assert.match(handoutMaster, /Edition V/u);
  assert.match(handoutMaster, /Training material/u);
  const themeTargets = [
    "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    "ppt/notesMasters/_rels/notesMaster1.xml.rels",
    "ppt/handoutMasters/_rels/handoutMaster1.xml.rels",
  ].map(
    (part) => /Target="\.\.\/theme\/(theme\d+\.xml)"/u.exec(xml(part))?.[1],
  );
  assert.equal(new Set(themeTargets).size, 3);
  for (const target of themeTargets) {
    assert.ok(target && files[`ppt/theme/${target}`]);
  }

  const notesPage = xml("ppt/notesSlides/notesSlide1.xml");
  assert.match(notesPage, /Presenter copy/u);
  assert.match(notesPage, /2 janvier 2026/u);
  assert.match(notesPage, /type="slidenum".*?<a:t>1<\/a:t>/u);
  assert.match(notesPage, /Speaker cue/u);
  assert.doesNotMatch(notesPage, /type="ftr"/u);
  assert.ok(!files["ppt/notesSlides/notesSlide2.xml"]);
  assert.doesNotMatch(
    xml("ppt/slides/slide1.xml"),
    /Presenter copy|Attendee copy/u,
  );
}

export const printHeaderFooterScenario: CapabilityScenario = {
  id: "mechanism-print-header-footer",
  capability: "footer-placeholder",
  description:
    "Independent notes and handout header/footer slots with native fixed and dynamic text.",
  visualCheckpoints: ["Slide previews contain only their canvas objects."],
  nativeCheckpoints: [
    "Open PowerPoint and WPS print previews for notes and handouts. Each print layout shows its own four corner settings.",
  ],
  jsx() {
    return createElement(
      Deck,
      props,
      createElement(
        Slide,
        { id: "annotated" },
        createElement(Shape, { id: "card", style: cardStyle }),
        createElement(Notes, null, "Speaker cue"),
      ),
      createElement(Slide, { id: "plain" }),
    );
  },
  document() {
    return deck(props).append(
      slide({ id: "annotated" }).append(
        shape({ id: "card", style: cardStyle }),
        notes("Speaker cue"),
      ),
      slide({ id: "plain" }),
    );
  },
  async assert({ preview, validation, pptx }) {
    assertPrintParts(validation, pptx);
    assert.deepEqual(
      preview.pages.map((page) => page.nodes.length),
      [1, 0],
    );

    const entries = unzipSync(pptx);
    const notesXml = strFromU8(entries["ppt/notesSlides/notesSlide1.xml"]!);
    const overrideCorner = `<p:sp><p:nvSpPr><p:cNvPr id="99" name="Header Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="hdr" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Custom Slide 1 Header</a:t></a:r></a:p></p:txBody></p:sp>`;
    entries["ppt/notesSlides/notesSlide1.xml"] = strToU8(
      notesXml.replace("</p:spTree>", `${overrideCorner}</p:spTree>`),
    );
    const imported = await createImporter(documentCapabilities)(
      new Uint8Array(zipSync(entries)),
    );
    const fallback = imported.report.diagnostics.find(
      (diagnostic) =>
        diagnostic.code === "compatibility-fallback" &&
        diagnostic.preferredMechanism === "notes-page-header-footer-override",
    );
    assert.ok(
      fallback,
      "Expected notes-page-header-footer-override diagnostic",
    );
    assert.equal(fallback.location.slideIndex, 0);
  },
  assertRelocatedRebuild: assertPrintParts,
};

export const printHeaderFooterMechanismVerifications = {
  "print-header-footer": {
    scenario: printHeaderFooterScenario,
    async assertNative({
      stage,
      pptx,
      validation,
      importedDocument,
      openEditableDocument,
    }) {
      assertPrintParts(validation, pptx);
      if (importedDocument !== undefined) {
        assert.deepEqual(
          structuredClone(importedDocument.props["notesHeaderFooter"]),
          props.notesHeaderFooter,
        );
        assert.deepEqual(
          structuredClone(importedDocument.props["handoutHeaderFooter"]),
          props.handoutHeaderFooter,
        );
      }
      if (stage !== "initial") return;
      const opened = await openEditableDocument?.();
      assert.deepEqual(
        opened?.report.diagnostics.filter(({ location }) =>
          /^ppt\/(?:notesMasters|handoutMasters|notesSlides)\//u.test(
            location.part,
          ),
        ),
        [],
      );
    },
  },
} satisfies {
  readonly "print-header-footer": MechanismVerificationEntry<
    typeof printHeaderFooterMechanism
  >;
};
