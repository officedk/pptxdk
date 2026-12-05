import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  build,
  codegen,
  defineSlideLayout,
  defineTheme,
  emit,
  font,
  importPptx,
  resolve,
  RichTextContainer,
} from "@officedk/pptxdk";
import { paint } from "@officedk/pptxdk/preview";
import {
  cell,
  deck,
  paragraph,
  row,
  shape,
  slide,
  slideLayout,
  slideMaster,
  span,
  table,
  text,
} from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

it("preserves the major Latin and East Asian slots of an imported free text box", async () => {
  const authored = deck({
    theme: defineTheme({
      fonts: {
        major: "Latin Headline",
        majorEastAsian: "East Asian Headline",
        minor: "Latin Body",
        minorEastAsian: "East Asian Body",
      },
    }),
  }).append(
    slide({ id: "headline" }).append(
      text("Title 中文", {
        style: {
          width: 320,
          height: 60,
          fontFamily: "major",
          eastAsianFontFamily: "major",
        },
      }),
    ),
  );
  const imported = await importPptx((await build(authored)).pptx);
  assert.deepEqual(imported.report.diagnostics, []);

  const resolution = await resolve(imported.document);
  assert.deepEqual(resolution.report.fonts.map(({ family }) => family).sort(), [
    "East Asian Headline",
    "Latin Headline",
  ]);

  for (const target of ["vanilla", "react"] as const) {
    const generated = codegen(imported.document, { target });
    const source = String(generated.files[generated.entry]);
    assert.match(source, /eastAsianFontFamily: "major"/u);
    assert.doesNotMatch(source, /padding(?:Top|Right|Bottom|Left)?:/u);
  }

  const { pptx } = await emit(resolution);
  const validation = await validatePptx(pptx);
  assert.deepEqual(validation.errors, []);
  const slideXml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
  assert.match(
    slideXml,
    /<a:latin typeface="\+mj-lt"\/><a:ea typeface="\+mj-ea"\/>/u,
  );
});

it("writes zero master insets and preserves individual layout and slide overrides", async () => {
  const layout = defineSlideLayout({
    name: "Inset Layout",
    placeholders: {
      title: { type: "title" },
      body: { type: "body", idx: 1, style: { paddingTop: 0 } },
    },
  });
  const authored = deck({ width: 640, height: 360 }).append(
    slideMaster({
      id: "insets",
      placeholders: {
        title: {
          type: "title",
          style: { left: 20, top: 20, width: 500, height: 60 },
        },
        body: {
          type: "body",
          idx: 1,
          style: { left: 20, top: 90, width: 500, height: 160, padding: 20 },
        },
      },
    }).append(slideLayout(layout)),
    slide({
      id: "inset-slide",
      layout,
      placeholders: {
        title: "Title",
        body: text("Body", { style: { paddingLeft: 0 } }),
      },
    }),
  );

  const { pptx } = await build(authored);
  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const rebuilt = await build(imported.document);
  for (const archive of [pptx, rebuilt.pptx]) {
    const parts = unzipSync(archive);
    const masterXml = strFromU8(parts["ppt/slideMasters/slideMaster1.xml"]!);
    assert.match(
      masterXml,
      /<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"\/>/u,
    );
    const layoutXml = strFromU8(parts["ppt/slideLayouts/slideLayout1.xml"]!);
    assert.match(layoutXml, /<a:bodyPr tIns="0"\/>/u);
    const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!);
    assert.match(slideXml, /<a:bodyPr lIns="0"\/>/u);
  }
});

it("materializes omitted DrawingML insets while preserving a supplied zero side", async () => {
  const layout = defineSlideLayout({ name: "Blank" });
  const authored = deck({ width: 640, height: 360 }).append(
    slideMaster({
      id: "external",
      placeholders: {
        title: {
          type: "title",
          style: { left: 20, top: 20, width: 500, height: 60 },
        },
      },
    }).append(slideLayout(layout)),
    slide({ id: "external-slide", layout, footer: "Footer" }).append(
      text("Free", { style: { width: 320, height: 60 } }),
      shape("Shape", { style: { width: 320, height: 60 } }),
      table({ style: { width: 320 }, columns: [160, 160] }).append(
        row({ style: { height: 60 } }).append(cell("Default"), cell("Zero")),
      ),
    ),
  );

  const parts = unzipSync((await build(authored)).pptx);
  const masterPart = "ppt/slideMasters/slideMaster1.xml";
  parts[masterPart] = strToU8(
    strFromU8(parts[masterPart]!).replace(/<a:bodyPr[^>]*\/>/u, "<a:bodyPr/>"),
  );
  const slidePart = "ppt/slides/slide1.xml";
  const slideXml = strFromU8(parts[slidePart]!);
  parts[slidePart] = strToU8(
    slideXml
      .replace(
        /<a:bodyPr wrap="[^"]+"[^>]*><a:noAutofit\/><\/a:bodyPr>/u,
        "<a:bodyPr/>",
      )
      .replaceAll(
        /<a:bodyPr wrap="[^"]+"[^>]*><a:noAutofit\/><\/a:bodyPr>/gu,
        '<a:bodyPr lIns="0"/>',
      )
      .replace(/<a:tcPr[^>]+>[\s\S]*?<\/a:tcPr>/u, "<a:tcPr/>"),
  );
  const imported = await importPptx(zipSync(parts));
  assert.deepEqual(imported.report.diagnostics, []);

  for (const target of ["vanilla", "react"] as const) {
    const generated = codegen(imported.document, { target });
    const source = String(generated.files[generated.entry]);
    assert.match(source, /paddingLeft: 9\.6/u);
    assert.match(source, /paddingTop: 4\.8/u);
    assert.match(source, /paddingLeft: 0/u);
    assert.match(source, /paddingRight: 9\.6/u);
  }

  const rebuilt = unzipSync((await build(imported.document)).pptx);
  const rebuiltMaster = strFromU8(rebuilt[masterPart]!);
  assert.match(
    rebuiltMaster,
    /<a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"\/>/u,
  );
  const rebuiltSlide = strFromU8(rebuilt[slidePart]!);
  assert.equal(
    [
      ...rebuiltSlide.matchAll(
        /lIns="0" tIns="45720" rIns="91440" bIns="45720"/gu,
      ),
    ].length,
    2,
  );
  assert.match(
    rebuiltSlide,
    /lIns="91440" tIns="45720" rIns="91440" bIns="45720"/u,
  );
  assert.match(
    rebuiltSlide,
    /<a:tcPr marL="91440" marR="91440" marT="45720" marB="45720"/u,
  );
  assert.match(rebuiltSlide, /<a:tcPr marL="0" marR="0" marT="0" marB="0"/u);
});

it("emits the East Asian face used by preview while inheriting explicit placeholder slots", async () => {
  const latin = font("Jost*", [
    {
      data: readFileSync(
        new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    },
  ]);
  const headline = font("ZCOOL XiaoWei", [
    {
      data: readFileSync(
        new URL("./assets/fonts/ZCOOLXiaoWei_400Regular.ttf", import.meta.url),
      ),
    },
  ]);
  const layout = defineSlideLayout({
    name: "Script Layout",
    placeholders: {
      title: {
        type: "title",
        style: {
          left: 20,
          top: 20,
          width: 500,
          height: 60,
          fontFamily: "major",
        },
      },
      body: {
        type: "body",
        idx: 1,
        style: {
          left: 20,
          top: 90,
          width: 500,
          height: 90,
          fontFamily: "minor",
        },
      },
    },
  });
  const authored = deck({
    width: 640,
    height: 360,
    theme: defineTheme({
      fonts: { major: latin, minor: latin, majorEastAsian: headline },
    }),
  }).append(
    slideMaster({
      id: "scripts",
      textStyles: {
        bodyStyle: { 1: { fontFamily: "major", eastAsianFontFamily: "major" } },
      },
    }).append(slideLayout(layout)),
    slide({
      id: "script-slide",
      layout,
      placeholders: {
        title: "Title 中文",
        body: [
          paragraph([span("Body 中文", { style: { fontFamily: latin } })], {
            style: { fontFamily: "minor" },
          }),
        ],
      },
    }),
  );
  const resolution = await resolve(authored);
  const preview = await paint(resolution);
  assert.deepEqual(preview.pages[0]?.errors, []);
  assert.ok(preview.pages[0]?.svg?.includes("<path"));
  const { pptx } = await emit(resolution, { embedFonts: "full" });
  const parts = unzipSync(pptx);
  const masterXml = strFromU8(parts["ppt/slideMasters/slideMaster1.xml"]!);
  assert.match(
    masterXml,
    /<p:bodyStyle><a:lvl1pPr><a:defRPr><a:latin typeface="\+mj-lt"\/><a:ea typeface="\+mj-ea"\/>/u,
  );
  const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!);
  assert.match(
    slideXml,
    /<a:rPr><a:ea typeface="\+mj-ea"\/><\/a:rPr><a:t xml:space="preserve">Title 中文/u,
  );
  assert.match(
    slideXml,
    /<a:rPr><a:latin typeface="Jost\*"[^>]*\/><a:cs typeface="Jost\*"\/><\/a:rPr><a:t xml:space="preserve">Body 中文/u,
  );

  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const rebuilt = await paint(await resolve(imported.document));
  assert.deepEqual(rebuilt.pages[0]?.errors, []);
  assert.equal(rebuilt.pages[0]?.svg, preview.pages[0]?.svg);
});

it("preserves zero and inherited sides of a footer linked to master and layout slots", async () => {
  const layout = defineSlideLayout({ name: "Footer Layout" });
  const authored = deck({ width: 640, height: 360 }).append(
    slideMaster({
      id: "footer-master",
      footerPlaceholders: {
        footer: { text: "Footer", style: { padding: 16 } },
      },
    }).append(
      slideLayout(layout).set({
        footerPlaceholders: { footer: { style: { paddingLeft: 0 } } },
      }),
    ),
    slide({ id: "footer-slide", layout, footer: { style: { paddingTop: 0 } } }),
  );

  const { pptx } = await build(authored);
  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const rebuilt = await build(imported.document);
  for (const archive of [pptx, rebuilt.pptx]) {
    const parts = unzipSync(archive);
    const layoutXml = strFromU8(parts["ppt/slideLayouts/slideLayout1.xml"]!);
    // The layout and slide inherit the master footer body instead of restating it.
    assert.match(layoutXml, /<a:bodyPr lIns="0"\/>/u);
    const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!);
    assert.match(slideXml, /<a:bodyPr tIns="0"\/>/u);
  }
});

it("inherits each footer inset from a generic master slot through a dedicated layout slot", async () => {
  const layout = defineSlideLayout({ name: "Mixed Footer Layout" });
  const authored = deck({ width: 640, height: 360 }).append(
    slideMaster({
      id: "mixed-footer",
      footerPlaceholders: { slideNumber: { visible: false } },
      placeholders: {
        foot: { type: "ftr", idx: 11, style: { padding: 16 } },
      },
    }).append(
      slideLayout(layout).set({
        footerPlaceholders: { footer: { idx: 11, style: { paddingLeft: 0 } } },
      }),
    ),
    slide({ id: "footer-slide", layout, footer: "Footer" }),
  );
  const { pptx } = await build(authored);
  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const rebuilt = await build(imported.document);
  for (const archive of [pptx, rebuilt.pptx]) {
    const parts = unzipSync(archive);
    const layoutXml = strFromU8(parts["ppt/slideLayouts/slideLayout1.xml"]!);
    const bodyPr = layoutXml.match(/<a:bodyPr[^>]*>/u)?.[0];
    assert.ok(bodyPr);
    assert.match(bodyPr, /lIns="0"/u);
    assert.doesNotMatch(bodyPr, /[trb]Ins=/u);
  }
});

it("materializes missing insets of an external layout footer without a matching master slot", async () => {
  const layout = defineSlideLayout({ name: "External Footer Layout" });
  const authored = deck({ width: 640, height: 360 }).append(
    slideMaster({
      id: "external-footer",
      placeholders: {
        date: { type: "dt", idx: 11, style: { padding: 16 } },
      },
    }).append(
      slideLayout(layout).set({
        footerPlaceholders: { footer: { idx: 11, style: { paddingLeft: 0 } } },
      }),
    ),
    slide({ id: "footer-slide", layout, footer: "Footer" }),
  );
  const layoutPart = "ppt/slideLayouts/slideLayout1.xml";
  const parts = unzipSync((await build(authored)).pptx);
  const xml = strFromU8(parts[layoutPart]!);
  const bodyPr = /<a:bodyPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:bodyPr>)/u;
  assert.match(xml, bodyPr);
  parts[layoutPart] = strToU8(xml.replace(bodyPr, '<a:bodyPr lIns="0"/>'));
  const imported = await importPptx(zipSync(parts));
  assert.deepEqual(imported.report.diagnostics, []);
  for (const target of ["vanilla", "react"] as const) {
    const generated = codegen(imported.document, { target });
    const source = String(generated.files[generated.entry]);
    assert.match(source, /paddingLeft: 0\b/u);
    assert.match(source, /paddingTop: 4\.8\b/u);
    assert.match(source, /paddingRight: 9\.6\b/u);
    assert.match(source, /paddingBottom: 4\.8\b/u);
  }
  const rebuilt = unzipSync((await build(imported.document)).pptx);
  assert.match(
    strFromU8(rebuilt[layoutPart]!),
    /<a:bodyPr[^>]* lIns="0" tIns="45720" rIns="91440" bIns="45720"/u,
  );
  const slideBodyPr = strFromU8(rebuilt["ppt/slides/slide1.xml"]!).match(
    /<a:bodyPr[^>]*>/u,
  )?.[0];
  assert.ok(slideBodyPr);
  assert.doesNotMatch(slideBodyPr, /[ltrb]Ins=/u);
});

it("preserves an empty external shape text body's insets when text is added", async () => {
  const authored = deck().append(
    slide({ id: "empty-shapes" }).append(
      shape("Remove me", { style: { width: 160, height: 60 } }),
      shape({ style: { width: 160, height: 60 } }),
    ),
  );
  const slidePart = "ppt/slides/slide1.xml";
  const parts = unzipSync((await build(authored)).pptx);
  const slideXml = strFromU8(parts[slidePart]!);
  parts[slidePart] = strToU8(
    slideXml.replace(
      /<p:txBody>[\s\S]*?<\/p:txBody>/u,
      '<p:txBody><a:bodyPr lIns="0"/><a:lstStyle/><a:p/></p:txBody>',
    ),
  );
  const imported = await importPptx(zipSync(parts));
  assert.deepEqual(imported.report.diagnostics, []);
  const [emptyBody, decoration] = imported.document.query
    .get("empty-shapes")
    .node.children.filter((child) => child instanceof RichTextContainer);
  assert.ok(emptyBody && decoration);
  assert.deepEqual(emptyBody.children, []);
  assert.deepEqual(decoration.children, []);
  const preview = await paint(await resolve(imported.document));
  assert.deepEqual(preview.pages[0]?.errors, []);

  emptyBody.content("Add text");
  decoration.content("Add label");
  const rebuilt = unzipSync((await build(imported.document)).pptx);
  const bodyPrs = [
    ...strFromU8(rebuilt[slidePart]!).matchAll(/<a:bodyPr[^>]*>/gu),
  ];
  assert.equal(bodyPrs.length, 2);
  assert.match(
    bodyPrs[0]![0],
    /lIns="0" tIns="45720" rIns="91440" bIns="45720"/u,
  );
  assert.match(bodyPrs[1]![0], /lIns="0" tIns="0" rIns="0" bIns="0"/u);
});
