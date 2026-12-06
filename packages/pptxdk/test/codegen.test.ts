import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  CodegenError,
  codegen,
  codegenDiagnosticCodeSchema,
  codegenDiagnosticSchema,
  codegenOptionsSchema,
  codegenRuntimeSchema,
  codegenTargetSchema,
  deckPropsSchema,
} from "@officedk/pptxdk";
import { CommonNode } from "@officedk/pptxdk";
import { createCodegen } from "@officedk/pptxdk/capabilities";
import {
  Deck,
  P,
  Section,
  Slide,
  Span,
  Text,
  expandDocument,
} from "@officedk/pptxdk/react";
import {
  audio,
  chart,
  deck,
  defineSlideLayout,
  font,
  image,
  paragraph,
  section,
  shape,
  slide,
  slideLayout,
  slideMaster,
  span,
  text,
  video,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";
import { describe, it } from "vitest";

import { verifyGeneratedSourcesTypecheck } from "./helpers/codegen-acceptance.ts";

function createSampleVanillaDeck() {
  return deck({ width: 960, height: 540 }).append(
    section({ name: "Opening" }).append(
      slide({ id: "cover" }).append(
        text("Quarterly Review", {
          id: "cover-title",
          style: {
            position: "absolute",
            left: 64,
            top: 80,
            width: 600,
            height: 60,
            fontSize: 28,
            fontWeight: "bold",
            color: "#111827",
          },
        }),
      ),
    ),
    section({ name: "Details" }).append(
      slide({ id: "summary" }).append(
        text(
          [
            paragraph(
              [
                span("Revenue ", { style: { fontWeight: "bold" } }),
                span("grew 18%"),
              ],
              { style: { align: "left" } },
            ),
            paragraph("Next steps"),
          ],
          {
            id: "summary-body",
            style: {
              position: "absolute",
              left: 64,
              top: 100,
              width: 640,
              height: 140,
            },
          },
        ),
      ),
      slide({ id: "closing" }).append(
        text("Thank you", {
          id: "closing-note",
          style: {
            position: "absolute",
            left: 64,
            top: 220,
            width: 480,
            height: 52,
          },
        }),
      ),
    ),
  );
}

async function createSampleReactDeck() {
  return expandDocument(
    createElement(
      Deck,
      { width: 960, height: 540 },
      createElement(
        Section,
        { name: "Opening" },
        createElement(
          Slide,
          { id: "cover" },
          createElement(
            Text,
            {
              id: "cover-title",
              style: {
                position: "absolute",
                left: 64,
                top: 80,
                width: 600,
                height: 60,
                fontSize: 28,
                fontWeight: "bold",
                color: "#111827",
              },
            },
            "Quarterly Review",
          ),
        ),
      ),
      createElement(
        Section,
        { name: "Details" },
        createElement(
          Slide,
          { id: "summary" },
          createElement(
            Text,
            {
              id: "summary-body",
              style: {
                position: "absolute",
                left: 64,
                top: 100,
                width: 640,
                height: 140,
              },
            },
            createElement(
              P,
              { style: { align: "left" } },
              createElement(
                Span,
                { style: { fontWeight: "bold" } },
                "Revenue ",
              ),
              createElement(Span, null, "grew 18%"),
            ),
            createElement(P, null, "Next steps"),
          ),
        ),
        createElement(
          Slide,
          { id: "closing" },
          createElement(
            Text,
            {
              id: "closing-note",
              style: {
                position: "absolute",
                left: 64,
                top: 220,
                width: 480,
                height: 52,
              },
            },
            "Thank you",
          ),
        ),
      ),
    ),
  );
}

describe("pptxdk public codegen acceptance", () => {
  it("generates typechecked vanilla and react sources from direct vanilla and expandDocument decks", async () => {
    const vanillaInput = createSampleVanillaDeck();
    const reactInput = await createSampleReactDeck();

    const sources = [
      { label: "direct-vanilla", doc: vanillaInput },
      { label: "direct-react", doc: reactInput },
    ] as const;

    const generatedCases = sources.flatMap(({ label, doc }) => {
      const vanillaGen = codegen(doc, { target: "vanilla" });
      const reactGen = codegen(doc, { target: "react" });
      assert.equal(vanillaGen.entry, "deck.ts");
      assert.equal(reactGen.entry, "deck.tsx");
      return [
        { label: `${label}:vanilla`, result: vanillaGen },
        { label: `${label}:react`, result: reactGen },
      ];
    });

    await verifyGeneratedSourcesTypecheck(generatedCases);
  }, 60_000);

  it("is deterministic across repeated calls and throws CodegenError with precise path on unexpressible declarations", () => {
    const doc = createSampleVanillaDeck();
    for (const target of ["vanilla", "react"] as const) {
      const first = codegen(doc, { target });
      const second = codegen(doc, { target });
      assert.equal(first.entry, second.entry);
      assert.deepEqual(Object.keys(first.files), Object.keys(second.files));
      for (const key of Object.keys(first.files)) {
        assert.deepEqual(first.files[key], second.files[key]);
      }
    }

    const trimmedCodegen = createCodegen([]);
    const trimmedChartDeck = deck({ width: 960, height: 540 }).append(
      section({ name: "Main" }).append(
        slide({ id: "s-chart" }).append(
          chart({
            id: "sales-chart",
            style: {
              position: "absolute",
              left: 60,
              top: 80,
              width: 400,
              height: 240,
            },
            groups: [
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
                series: [{ name: "North", values: [10, 20] }],
              },
            ],
          }),
        ),
      ),
    );

    assert.throws(
      () => trimmedCodegen(trimmedChartDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unsupported-declaration" &&
        error.diagnostics[0]?.path === "deck/slide[s-chart]/chart[sales-chart]",
    );

    const unknownDeclDeck = deck({ width: 960, height: 540 }).append(
      section({ name: "Main" }).append(
        slide({ id: "s-unknown" }).append(
          new CommonNode("custom-unsupported", "custom-unsupported", {
            id: "unknown-widget",
          }),
        ),
      ),
    );

    assert.throws(
      () => codegen(unknownDeclDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unsupported-declaration" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s-unknown]/custom-unsupported[unknown-widget]",
    );

    const invalidNumberDeck = deck({ width: 960, height: 540 }).append(
      slide({ id: "s-bad" }).append(
        text("Bad left", {
          id: "bad-text",
          style: {
            position: "absolute",
            left: Number.NaN,
            top: 20,
            width: 200,
            height: 40,
          },
        }),
      ),
    );

    assert.throws(
      () => codegen(invalidNumberDeck, { target: "react" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s-bad]/text[bad-text]@style.left",
    );
  });

  it("preserves backslashes and HTML entity sequences in JSX string attributes across codegen and typecheck", async () => {
    const escLayout = defineSlideLayout({ id: "esc-layout", name: "Esc" });
    const doc = deck({ width: 960, height: 540 }).append(
      slideMaster({
        id: "m-esc",
        headerFooter: { footer: true, dateTime: false, slideNumber: false },
        footerPlaceholders: { footer: { text: "Default" } },
      }).append(slideLayout(escLayout)),
      section({ name: "Sec C:\\Temp &copy; 2026" }).append(
        slide({
          id: "s-esc",
          layout: escLayout,
          footer: "Path C:\\Temp &copy; 2026",
        }).append(
          shape("C:\\Users\\Alice &lt;tag&gt; &amp; Co.", {
            id: "sh-esc",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 160,
              height: 50,
            },
          }),
        ),
      ),
    );

    const cases = [
      { label: "esc:vanilla", result: codegen(doc, { target: "vanilla" }) },
      { label: "esc:react", result: codegen(doc, { target: "react" }) },
    ];
    await verifyGeneratedSourcesTypecheck(cases);
  }, 60_000);

  it("emits sidecar assets.ts for embedded media and fonts across node and web runtimes and passes isolated Web tsc", async () => {
    assert.equal(codegenRuntimeSchema.parse("node"), "node");
    assert.equal(codegenRuntimeSchema.parse("web"), "web");
    assert.equal(codegenRuntimeSchema.safeParse("deno").success, false);

    const fontBytes = new Uint8Array(
      readFileSync(
        new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    );
    const pngBytes = new Uint8Array(
      Buffer.from(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
        "base64",
      ),
    );
    const mp4Bytes = new Uint8Array(
      Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
    );
    const wavBytes = new Uint8Array(128044);
    wavBytes.set(
      Buffer.from(
        "5249464624f4010057415645666d74201000000001000100803e0000007d0000020010006461746100f40100",
        "hex",
      ),
    );

    const mediaFont = font("Jost*", [
      { weight: 400, style: "normal", data: fontBytes },
    ]);
    const mediaDeck = deck({
      width: 960,
      height: 540,
      theme: { fonts: { minor: mediaFont } },
    }).append(
      slide({ id: "media-slide" }).append(
        text("Web runtime assets", {
          id: "heading",
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 320,
            height: 48,
            fontFamily: mediaFont,
          },
        }),
        image({
          id: "hero-img",
          src: pngBytes,
          style: {
            position: "absolute",
            left: 40,
            top: 110,
            width: 80,
            height: 80,
          },
        }),
        video({
          id: "hero-vid",
          src: mp4Bytes,
          poster: pngBytes,
          style: {
            position: "absolute",
            left: 160,
            top: 110,
            width: 160,
            height: 90,
          },
        }),
        audio({
          id: "hero-aud",
          src: wavBytes,
          style: {
            position: "absolute",
            left: 360,
            top: 110,
          },
        }),
      ),
    );

    const nodeCases = [];
    const webCases = [];
    for (const target of ["vanilla", "react"] as const) {
      const nodeGen = codegen(mediaDeck, { target, runtime: "node" });
      const webGen = codegen(mediaDeck, { target, runtime: "web" });

      assert.equal(webGen.files[webGen.entry], nodeGen.files[nodeGen.entry]);
      assert.doesNotMatch(nodeGen.files[nodeGen.entry] as string, /node:fs/u);
      assert.match(
        nodeGen.files[nodeGen.entry] as string,
        /from "\.\/assets\.ts";/u,
      );

      const nodeAssets = nodeGen.files["assets.ts"] as string;
      const webAssets = webGen.files["assets.ts"] as string;
      assert.match(nodeAssets, /import \{ readFileSync \} from "node:fs";/u);
      assert.doesNotMatch(webAssets, /node:fs/u);
      assert.doesNotMatch(webAssets, /^\s*import\s/mu);
      assert.match(webAssets, /await \(await fetch\(new URL/u);

      nodeCases.push({ label: `media:node:${target}`, result: nodeGen });
      webCases.push({ label: `media:web:${target}`, result: webGen });
    }

    await verifyGeneratedSourcesTypecheck(nodeCases, { runtime: "node" });
    await verifyGeneratedSourcesTypecheck(webCases, { runtime: "web" });
  }, 60_000);
});

describe("footer-placeholder author schema invariants", () => {
  it("validates BCP 47 lang on PrintDateTimeValue objects", () => {
    assert.equal(
      deckPropsSchema.safeParse({
        notesHeaderFooter: { dateTime: { format: "datetime1", lang: "en-US" } },
      }).success,
      true,
    );
    assert.equal(
      deckPropsSchema.safeParse({
        notesHeaderFooter: {
          dateTime: { format: "datetime1", lang: "not a valid lang!" },
        },
      }).success,
      false,
    );
  });

  it("reports invalid print date language as an unexpressible codegen value", () => {
    const invalidLangDeck = deck({
      notesHeaderFooter: {
        dateTime: { format: "datetime1", lang: "bad lang!" },
      },
    }).append(slide({ id: "s1" }));
    assert.throws(
      () => codegen(invalidLangDeck, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value",
    );
  });
});

describe("Core codegen contract through the public package", () => {
  it("parses supported targets, options, runtimes, and diagnostic schemas", () => {
    assert.equal(codegenTargetSchema.parse("vanilla"), "vanilla");
    assert.equal(codegenTargetSchema.parse("react"), "react");
    assert.equal(codegenTargetSchema.safeParse("other").success, false);
    assert.equal(codegenRuntimeSchema.parse("node"), "node");
    assert.equal(codegenRuntimeSchema.parse("web"), "web");
    assert.equal(codegenRuntimeSchema.safeParse("deno").success, false);
    assert.deepEqual(codegenOptionsSchema.parse({ target: "react" }), {
      target: "react",
    });
    assert.equal(
      codegenOptionsSchema.safeParse({ target: "react", runtime: "deno" })
        .success,
      false,
    );
    assert.equal(
      codegenDiagnosticCodeSchema.parse("invalid-options"),
      "invalid-options",
    );
  });

  it("generates deterministic vanilla and react entry files for sectioned empty decks", () => {
    const doc = deck({ width: 960, height: 540 }).append(
      section({ name: "Overview" }).append(slide({ id: "intro" })),
      section({ name: "Empty Section" }),
    );
    const generate = createCodegen([]);
    const vanilla = generate(doc, { target: "vanilla" });
    assert.equal(vanilla.entry, "deck.ts");
    assert.deepEqual(Object.keys(vanilla.files), ["deck.ts"]);
    assert.match(vanilla.files["deck.ts"] as string, /export default deck\(/u);
    assert.match(
      vanilla.files["deck.ts"] as string,
      /section\(\{\s*name:\s*"Empty Section"/u,
    );
    const react = generate(doc, { target: "react" });
    assert.equal(react.entry, "deck.tsx");
    assert.match(
      react.files["deck.tsx"] as string,
      /<Section name="Empty Section" \/>/u,
    );
    assert.equal(
      generate(doc, { target: "vanilla", runtime: "node" }).files["deck.ts"],
      generate(doc, { target: "vanilla", runtime: "web" }).files["deck.ts"],
    );
  });

  it("throws CodegenError with precise paths on invalid documents, unsupported declarations, and unexpressible values", () => {
    const generate = createCodegen([]);
    assert.throws(
      () => generate(slide({ id: "s1" }), { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path === "deck",
    );
    assert.throws(
      () =>
        generate(
          deck({ width: Number.NaN, height: 540 }).append(slide({ id: "s1" })),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.field === "width" &&
        codegenDiagnosticSchema.safeParse(error.diagnostics[0]).success,
    );
    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(
              new CommonNode("widget", "widget", { id: "w1" }),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unsupported-declaration" &&
        error.diagnostics[0]?.path === "deck/slide[s1]/widget[w1]",
    );
    assert.throws(
      () =>
        generate(
          deck().append(
            slide({
              id: "s-tr",
              transition: { type: "transition", kind: "fade" } as never,
            }),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unsupported-slide-property" &&
        error.diagnostics[0]?.path === "deck/slide[s-tr]@transition",
    );
    assert.throws(
      () =>
        generate(deck().append(slide({ id: "s1" })), {
          target: "bad" as never,
        }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-options",
    );
  });

  it("disambiguates reserved, non-Latin, and colliding identifiers deterministically", () => {
    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "slide" }),
      slide({ id: "封面" }),
      slide({ id: "hero-1" }),
      slide({ id: "hero_1" }),
    );
    const generate = createCodegen([]);
    const first = generate(doc, { target: "vanilla" });
    const second = generate(doc, { target: "vanilla" });
    assert.equal(first.files["deck.ts"], second.files["deck.ts"]);
    const vanillaSource = first.files["deck.ts"] as string;
    assert.doesNotMatch(vanillaSource, /\bconst slide = slide\(/u);
    assert.match(vanillaSource, /\bconst slide2 = slide\(/u);
    assert.match(vanillaSource, /id: "封面"/u);
    assert.match(vanillaSource, /\bconst hero1Slide = slide\(/u);
    assert.match(vanillaSource, /\bconst hero1Slide2 = slide\(/u);

    const reactSource = generate(doc, { target: "react" }).files[
      "deck.tsx"
    ] as string;
    assert.doesNotMatch(reactSource, /\bfunction Slide\(/u);
    assert.match(reactSource, /\bfunction Slide2\(/u);
  });
});
