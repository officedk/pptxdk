import assert from "node:assert/strict";

import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { footerPlaceholderCapability } from "#/capabilities/footer-placeholder/entry.ts";
import { printHeaderFooterSchema } from "#/capabilities/footer-placeholder/print-header-footer.ts";
import { mastersCapability } from "#/capabilities/masters/entry.ts";
import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  deck,
  notes,
  slide,
  slideLayout,
  slideMaster,
} from "#/document/document.ts";
import { createImporter, createResolver, emit } from "#/document/stages.ts";
import { CommonNode } from "#/kernel/document.ts";

describe("footer-placeholder and print-header-footer unit invariants", () => {
  it("validates BCP 47 lang on PrintDateTimeValue objects", () => {
    assert.equal(
      printHeaderFooterSchema.safeParse({
        dateTime: { format: "datetime1", lang: "en-US" },
      }).success,
      true,
    );
    assert.equal(
      printHeaderFooterSchema.safeParse({
        dateTime: { format: "datetime1", lang: "not a valid lang!" },
      }).success,
      false,
    );
  });

  it("reports 0-based slideIndex when a notesSlide corner overrides notesMaster header/footer", async () => {
    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(
      deck({
        notesHeaderFooter: { header: "Master Header", footer: "Master Footer" },
      }).append(slide({ id: "s1" }).append(notes("Slide 1 speaker notes"))),
    );
    const { pptx } = await emit(resolution);
    const archive = unzipSync(pptx);
    const notesXml = strFromU8(archive["ppt/notesSlides/notesSlide1.xml"]!);
    const overrideCorner = `<p:sp><p:nvSpPr><p:cNvPr id="99" name="Header Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="hdr" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Custom Slide 1 Header</a:t></a:r></a:p></p:txBody></p:sp>`;
    archive["ppt/notesSlides/notesSlide1.xml"] = strToU8(
      notesXml.replace("</p:spTree>", `${overrideCorner}</p:spTree>`),
    );
    const mutatedPptx = zipSync(archive);

    const imported = await createImporter(documentCapabilities)(mutatedPptx);
    const fallbackDiag = imported.report.diagnostics.find(
      (d) =>
        d.code === "compatibility-fallback" &&
        d.preferredMechanism === "notes-page-header-footer-override",
    );
    assert.ok(
      fallbackDiag,
      "Expected notes-page-header-footer-override diagnostic",
    );
    assert.equal(fallbackDiag.location.slideIndex, 0);
  });

  it("reads master footerPlaceholders only when a registered capability owns the master footerPlaceholders slot", async () => {
    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(
      deck().append(
        slideMaster({
          id: "m1",
          headerFooter: { dateTime: true, footer: true, slideNumber: true },
          footerPlaceholders: {
            dateTime: {
              format: "datetime1",
              style: {
                position: "absolute",
                left: 40,
                top: 500,
                width: 180,
                height: 24,
              },
            },
          },
        }).append(slideLayout({ id: "l1", name: "Main" })),
        slide({ id: "s1", footer: "Confidential" }),
      ),
    );
    const { pptx } = await emit(resolution);

    const withFooter = await createImporter([
      mastersCapability,
      footerPlaceholderCapability,
    ])(pptx);
    const masterWithFooter = withFooter.document.children.find(
      (child): child is CommonNode =>
        child instanceof CommonNode && child.type === "slide-master",
    );
    assert.equal(
      (
        masterWithFooter?.props["footerPlaceholders"] as
          | { readonly dateTime?: { readonly format?: string } }
          | undefined
      )?.dateTime?.format,
      "datetime1",
    );
    assert.equal(withFooter.report.diagnostics.length, 0);

    const withoutFooter = await createImporter([mastersCapability])(pptx);
    assert.ok(
      withoutFooter.report.diagnostics.some(
        (d) =>
          d.code === "unsupported-mechanism" &&
          d.mechanismHint === "text-field:datetime1",
      ),
    );
  });

  it("formats PrintHeaderFooter dynamic dateTime in UTC and enforces BCP 47 lang in codegen", async () => {
    const generate = createCodegen(documentCapabilities);
    const printDeck = deck({
      notesHeaderFooter: {
        header: "Internal Notes",
        dateTime: { format: "datetime1", lang: "en-US" },
        pageNumber: true,
      },
      handoutHeaderFooter: {
        footer: "Handout Copy",
        dateTime: "2026 Q2",
      },
    }).append(slide({ id: "s1" }).append(notes("Body")));

    const resolution = await createResolver(documentCapabilities)(printDeck, {
      referenceDate: "2007-10-13T01:28:34+09:00",
    });
    const { pptx } = await emit(resolution);
    const archive = unzipSync(pptx);
    const notesMasterXml = strFromU8(
      archive["ppt/notesMasters/notesMaster1.xml"]!,
    );
    assert.match(notesMasterXml, /10\/12\/2007/u);

    const reactSource = generate(printDeck, { target: "react" }).files[
      "deck.tsx"
    ] as string;
    assert.match(reactSource, /notesHeaderFooter=\{\{/u);
    assert.match(reactSource, /handoutHeaderFooter=\{\{/u);

    const invalidLangDeck = deck({
      notesHeaderFooter: {
        dateTime: { format: "datetime1", lang: "bad lang!" },
      },
    }).append(slide({ id: "s1" }));
    assert.throws(
      () => generate(invalidLangDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value",
    );
  });
  it("inherits footer placeholder body properties from the master on layouts and slides", async () => {
    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(
      deck({ width: 960, height: 540 }).append(
        slideMaster({
          id: "m1",
          footerPlaceholders: {
            footer: {
              text: "Master footer",
              style: { verticalAlign: "middle" },
            },
          },
        }).append(
          slideLayout({
            id: "l1",
            name: "Main",
            footerPlaceholders: { footer: { text: "Layout footer" } },
          }),
          slideLayout({
            id: "l2",
            name: "Overridden",
            footerPlaceholders: {
              footer: {
                text: "Layout footer",
                style: { verticalAlign: "bottom" },
              },
            },
          }),
        ),
        slide({ id: "s1", footer: "Slide footer" }),
      ),
    );
    const { pptx } = await emit(resolution);
    const archive = unzipSync(pptx);
    const footerBody = (part: string): string => {
      const xml = strFromU8(archive[part]!);
      const match =
        /<p:ph type="ftr"[^>]*\/>[\s\S]*?<p:txBody>(<a:bodyPr[^>]*\/>|<a:bodyPr[^>]*>[\s\S]*?<\/a:bodyPr>)/u.exec(
          xml,
        );
      assert.ok(match, `Expected a footer placeholder text body in ${part}`);
      return match[1]!;
    };

    // The master owns the footer text body defaults.
    assert.match(
      footerBody("ppt/slideMasters/slideMaster1.xml"),
      /<a:bodyPr [^>]*wrap="square"/u,
    );
    assert.match(
      footerBody("ppt/slideMasters/slideMaster1.xml"),
      /<a:noAutofit\/>/u,
    );
    // Layout and slide inherit instead of restating the master defaults.
    assert.equal(
      footerBody("ppt/slideLayouts/slideLayout1.xml"),
      "<a:bodyPr/>",
    );
    assert.equal(footerBody("ppt/slides/slide1.xml"), "<a:bodyPr/>");
    // An explicit layout override still reaches the written text body.
    assert.match(
      footerBody("ppt/slideLayouts/slideLayout2.xml"),
      /<a:bodyPr anchor="b"\/>/u,
    );
  });
});
