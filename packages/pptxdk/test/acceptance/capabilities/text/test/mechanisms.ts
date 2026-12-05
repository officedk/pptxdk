import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { importPptx, resolve } from "@officedk/pptxdk";
import type {
  embeddedFontMechanism,
  textBoxMechanism,
  textFieldDateTimeMechanism,
  textFieldSlideNumMechanism,
  textPlaceholderMechanism,
} from "@pptxdk/core/capabilities/text";
import {
  dateTime,
  deck,
  box,
  cell,
  chart,
  notes,
  row,
  shape,
  table,
  linearGradient,
  radialGradient,
  type ChartProps,
  type TextStyle,
  defineSlideLayout,
  font,
  paragraph,
  slide,
  slideLayout,
  slideMaster,
  slideNumber,
  span,
  sub,
  sup,
  text,
} from "@pptxdk/core/document";
import { defineTheme } from "@pptxdk/core/kernel";
import type { ValidationResult } from "@pptxdk/validation";
import { strFromU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import {
  Box,
  Cell,
  Chart,
  DateTime,
  Notes,
  P,
  Row,
  Shape,
  SlideNumber,
  Span,
  Sub,
  Sup,
  Table,
  Text,
} from "../../../adapters.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import type {
  ExhaustiveMechanismVerificationMap,
  MechanismVerificationEntry,
} from "../../../mechanism-verification.ts";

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

const linear = linearGradient(90, "#CC0000", "#0044EE");
const radial = radialGradient("#DDFBFF", "#194974");
const stroke = { color: "#392745", width: 2, style: "dashed" } as const;
const effects = {
  color: linear,
  fontFamily: jostFont,
  fontSize: 22,
  textStroke: stroke,
} satisfies TextStyle;
const effectsLayout = defineSlideLayout({
  id: "text-effects-layout",
  name: "Effects Layout",
  preserve: true,
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 32,
        top: 8,
        width: 500,
        height: 36,
        ...effects,
      },
    },
  },
});
const shapeEffects = {
  id: "effect-shape",
  style: {
    ...effects,
    position: "absolute",
    left: 32,
    top: 49,
    width: 240,
    height: 38,
    color: radial,
    background: "#E5EFFF",
  },
} as const;
const boxEffects = {
  id: "effect-box",
  style: {
    ...effects,
    position: "absolute",
    left: 32,
    top: 94,
    width: 240,
    height: 38,
    background: "#F6F4E3",
  },
} as const;
const tableEffects = {
  id: "effect-table",
  columns: [224],
  style: {
    position: "absolute",
    left: 32,
    top: 136,
    width: 224,
  },
} as const;
const chartEffects = {
  id: "effect-chart",
  legend: { position: "bottom", style: { color: radial, textStroke: "none" } },
  title: {
    text: "Chart Heading",
    style: { color: radial, textStroke: stroke },
  },
  style: {
    ...effects,
    fontSize: 12,
    position: "absolute",
    left: 288,
    top: 52,
    width: 300,
    height: 270,
  },
  axes: {
    x: { kind: "category", style: { color: radial }, title: "Category" },
    y: {
      kind: "value",
      title: {
        text: "Amount",
        style: { color: "#202020", textStroke: "none" },
      },
    },
  },
  groups: [
    {
      kind: "column",
      axes: { category: "x", value: "y" },
      data: { kind: "shared-categories", categories: ["One", "Two"] },
      series: [
        {
          name: "Values",
          values: [2, 3],
          points: {
            0: { dataLabels: { style: { color: linear, textStroke: "none" } } },
          },
        },
        {
          name: "Other",
          values: [1, 2],
          dataLabels: {
            style: {
              color: linear,
              textStroke: { color: "#304268", width: 1.5, style: "dashed" },
            },
          },
        },
      ],
      dataLabels: {
        value: true,
        style: {
          color: radial,
          textStroke: { color: "#625199", width: 1, style: "dotted" },
        },
      },
    },
  ],
} as const satisfies ChartProps;

const secondChartEffects = {
  ...chartEffects,
  id: "effect-chart-two",
  legend: false,
  title: "Second Chart",
  style: {
    ...chartEffects.style,
    left: 32,
    top: 190,
    width: 240,
    height: 160,
    color: radial,
  },
} as const satisfies ChartProps;

export const textBoxRoundtripScenario: CapabilityScenario = {
  id: "mechanism-text-box-roundtrip",
  capability: "text",
  description:
    "Text boxes and shared glyph gradients and outlines across shape, layout, table, chart, placeholder, and speaker notes.",
  visualCheckpoints: [
    "Slide 1 shows aligned text boxes; slide 2 shows outlines and gradients spanning character shapes.",
  ],
  nativeCheckpoints: [
    "Initial and roundtrip PPTX retain editable text boxes, text gradients and outlines, and placeholder outline clearing.",
  ],
  emitOptions: { embedFonts: "full" },
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        { id: "text-effects-master", name: "Effects Master", preserve: true },
        createElement(SlideLayout, { layout: effectsLayout }),
      ),
      createElement(
        Slide,
        { id: "text-roundtrip" },
        createElement(
          Text,
          {
            id: "headline",
            name: "Headline",
            style: {
              position: "absolute",
              left: 32,
              top: 28,
              width: 320,
              height: 48,
              fontFamily: jostFont,
              fontSize: "24pt",
              color: "#111827",
              align: "left",
              verticalAlign: "top",
            },
          },
          "Imported Headline",
        ),
        createElement(
          Text,
          {
            id: "caption",
            name: "Caption",
            style: {
              position: "absolute",
              left: 32,
              top: 96,
              width: 320,
              height: 64,
              fontFamily: jostFont,
              fontSize: "14pt",
              color: "#334155",
              align: "center",
              verticalAlign: "middle",
              padding: [6, 12, 6, 12],
            },
          },
          "Roundtrip Body Text",
        ),
      ),
      createElement(
        Slide,
        {
          id: "text-effects",
          layout: effectsLayout,
          placeholders: {
            title: createElement(
              Text,
              { style: { textStroke: "none" } },
              "Inherited Gradient",
            ),
          },
        },
        createElement(Shape, shapeEffects, "Radial Shape"),
        createElement(
          Box,
          boxEffects,
          createElement(
            Text,
            { id: "box-label", style: { width: 200, height: 33 } },
            "Inherited Box",
          ),
        ),
        createElement(
          Table,
          tableEffects,
          createElement(
            Row,
            null,
            createElement(
              Cell,
              { style: { ...effects, color: radial } },
              "Single Run Cell",
            ),
          ),
        ),
        createElement(Chart, chartEffects),
        createElement(Chart, secondChartEffects),
        createElement(
          Notes,
          { style: { ...effects, color: radial } },
          "Styled Notes",
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "text-effects-master",
        name: "Effects Master",
        preserve: true,
      }).append(slideLayout(effectsLayout)),
      slide({ id: "text-roundtrip" }).append(
        text("Imported Headline", {
          id: "headline",
          name: "Headline",
          style: {
            position: "absolute",
            left: 32,
            top: 28,
            width: 320,
            height: 48,
            fontFamily: jostFont,
            fontSize: "24pt",
            color: "#111827",
            align: "left",
            verticalAlign: "top",
          },
        }),
        text("Roundtrip Body Text", {
          id: "caption",
          name: "Caption",
          style: {
            position: "absolute",
            left: 32,
            top: 96,
            width: 320,
            height: 64,
            fontFamily: jostFont,
            fontSize: "14pt",
            color: "#334155",
            align: "center",
            verticalAlign: "middle",
            padding: [6, 12, 6, 12],
          },
        }),
      ),
      slide({
        id: "text-effects",
        layout: effectsLayout,
        placeholders: {
          title: text("Inherited Gradient", { style: { textStroke: "none" } }),
        },
      }).append(
        shape("Radial Shape", shapeEffects),
        box(boxEffects).append(
          text("Inherited Box", {
            id: "box-label",
            style: { width: 200, height: 33 },
          }),
        ),
        table(tableEffects).append(
          row().append(
            cell("Single Run Cell", { style: { ...effects, color: radial } }),
          ),
        ),
        chart(chartEffects),
        chart(secondChartEffects),
        notes("Styled Notes", { style: { ...effects, color: radial } }),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.slides.length, 2);
    assert.equal(validation.slides[0]?.objects.length, 2);
  },
};

export const textFieldSlideNumRoundtripScenario: CapabilityScenario = {
  id: "mechanism-text-field-slidenum-roundtrip",
  capability: "text",
  description:
    "Dual-author rich-text scenario with embedded font and native <a:fld type='slidenum'> field across 2 slides.",
  visualCheckpoints: [
    "Page 1 shows 'Slide 1'; Page 2 shows 'Slide 2' in Jost* with embedded font roundtrip.",
  ],
  nativeCheckpoints: [
    "Both initial and roundtrip PPTX emit <a:fld type='slidenum'> with valid GUID id and embedded Jost* font.",
  ],
  emitOptions: { embedFonts: "full" },
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "p1" },
        createElement(
          Text,
          {
            id: "num-1",
            name: "Num1",
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 240,
              height: 48,
              fontFamily: jostFont,
              fontSize: "18pt",
              color: "#0F172A",
            },
          },
          createElement(P, null, "Slide ", createElement(SlideNumber, null)),
        ),
      ),
      createElement(
        Slide,
        { id: "p2" },
        createElement(
          Text,
          {
            id: "num-2",
            name: "Num2",
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 240,
              height: 48,
              fontFamily: jostFont,
              fontSize: "18pt",
              color: "#0F172A",
            },
          },
          createElement(P, null, "Slide ", createElement(SlideNumber, null)),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "p1" }).append(
        text([paragraph(["Slide ", slideNumber()])], {
          id: "num-1",
          name: "Num1",
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 240,
            height: 48,
            fontFamily: jostFont,
            fontSize: "18pt",
            color: "#0F172A",
          },
        }),
      ),
      slide({ id: "p2" }).append(
        text([paragraph(["Slide ", slideNumber()])], {
          id: "num-2",
          name: "Num2",
          style: {
            position: "absolute",
            left: 24,
            top: 24,
            width: 240,
            height: 48,
            fontFamily: jostFont,
            fontSize: "18pt",
            color: "#0F172A",
          },
        }),
      ),
    );
  },
  assert({ validation }) {
    assert.equal(validation.slides.length, 2);
  },
};

const dynamicDateTheme = defineTheme({
  fonts: { major: jostFont, minor: jostFont },
});
const dynamicDateMaster = {
  id: "date-master",
  name: "Date master",
  footerPlaceholders: { dateTime: { format: "datetime3" } },
} as const;
const dynamicDateLayout = defineSlideLayout({
  id: "date-layout",
  name: "Date layout",
  placeholders: {
    body: {
      type: "body",
      idx: 13,
      style: { left: 220, top: 80, width: 180, height: 40 },
    },
    date: {
      type: "dt",
      idx: 12,
      style: { left: 220, top: 24, width: 180, height: 40 },
    },
  },
  footerPlaceholders: {
    dateTime: { format: "datetime5", style: { lang: "fr-FR" } },
  },
});
const dynamicDatePage = {
  id: "dates",
  layout: dynamicDateLayout,
  dateTime: true,
} as const;
const dynamicDateBox = {
  id: "stamp",
  name: "Stamp",
  style: { position: "absolute", left: 24, top: 24, width: 170, height: 40 },
} as const;

const dynamicDateStamp = {
  format: "datetime13",
  style: { color: linear, textStroke: stroke },
} as const;

function assertDynamicDateFields(validation: ValidationResult): void {
  const page = validation.slides[0];
  const stamp = page?.objects.find((object) => object.name === "Stamp");
  const slot = page?.objects.find((object) => object.placeholder?.idx === 12);
  assert.equal(stamp?.text?.paragraphs[0]?.runs[1]?.field, "datetime13");
  assert.equal(slot?.text?.paragraphs[0]?.runs[0]?.field, "datetime7");
  const body = page?.objects.find((object) => object.placeholder?.idx === 13);
  assert.equal(body?.text?.paragraphs[0]?.runs[0]?.field, "datetime4");
  const master = validation.masters?.[0];
  assert.equal(
    master?.footerPlaceholders?.find((item) => item.kind === "dt")
      ?.dateTimeFormat,
    "datetime3",
  );
  assert.equal(
    master?.layouts[0]?.footerPlaceholders?.find(
      (item) => item.kind === "dt" && item.idx !== 12,
    )?.dateTimeFormat,
    "datetime5",
  );
  const footer = page?.footerPlaceholders?.find((item) => item.kind === "dt");
  assert.equal(footer?.dateTimeFormat, "datetime5");
  assert.equal(footer?.text, "2-janv.-26");
}

export const dynamicDateRoundtripScenario: CapabilityScenario = {
  id: "mechanism-text-field-datetime-roundtrip",
  capability: "text",
  description:
    "Editable dynamic date fields in inline text, a named date slot, and slide footers.",
  visualCheckpoints: [
    "Inline time, named date slot and localized footer display the fixed UTC reference date.",
  ],
  nativeCheckpoints: [
    "PowerPoint and WPS can refresh the inline and footer fields using their individual date formats.",
  ],
  assertRelocatedRebuild: assertDynamicDateFields,
  emitOptions: { embedFonts: "full" },
  jsx() {
    return createElement(
      Deck,
      { width: 480, height: 240, theme: dynamicDateTheme },
      createElement(
        SlideMaster,
        dynamicDateMaster,
        createElement(SlideLayout, { layout: dynamicDateLayout }),
      ),
      createElement(
        Slide,
        {
          ...dynamicDatePage,
          placeholders: {
            date: createElement(DateTime, { format: "datetime7" }),
            body: createElement(DateTime, { format: "datetime4" }),
          },
        },
        createElement(
          Text,
          dynamicDateBox,
          createElement(
            P,
            null,
            "At ",
            createElement(DateTime, dynamicDateStamp),
          ),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 480, height: 240, theme: dynamicDateTheme }).append(
      slideMaster(dynamicDateMaster).append(slideLayout(dynamicDateLayout)),
      slide({
        ...dynamicDatePage,
        placeholders: {
          date: dateTime({ format: "datetime7" }),
          body: dateTime({ format: "datetime4" }),
        },
      }).append(
        text(paragraph("At ", dateTime(dynamicDateStamp)), dynamicDateBox),
      ),
    );
  },
  assert({ resolution }) {
    assert.equal(resolution.slide("dates").get("stamp").text, "At 9:04:05 AM");
    assert.equal(
      resolution.slide("dates").footer?.dateTime?.text,
      "2-janv.-26",
    );
  },
};

const embeddedTheme = defineTheme({
  fonts: { major: jostFont, minor: jostFont },
});

export const embeddedFontRoundtripScenario: CapabilityScenario = {
  id: "mechanism-embedded-font-roundtrip",
  capability: "text",
  description:
    "Dual-author embedded font subset roundtrip covering theme minor font and explicit bold Span.",
  visualCheckpoints: [
    "Single-slide white canvas with theme minor Jost* regular and explicit Jost* bold runs.",
  ],
  nativeCheckpoints: [
    "Both initial and roundtrip PPTX embed ppt/fonts/*.fntdata via <p:embeddedFontLst> and preserve +mn-lt theme reference.",
  ],
  emitOptions: { embedFonts: "subset" },
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360, theme: embeddedTheme },
      createElement(
        Slide,
        { id: "fonts" },
        createElement(
          Text,
          {
            id: "rich-font",
            name: "RichFont",
            style: {
              position: "absolute",
              left: 32,
              top: 32,
              width: 360,
              height: 64,
              fontFamily: "minor",
              fontSize: "20pt",
              color: "#1E293B",
            },
          },
          createElement(
            P,
            null,
            "Theme ",
            createElement(
              Span,
              { style: { fontFamily: jostFont, fontWeight: "bold" } },
              "Embedded",
            ),
          ),
          createElement(
            P,
            { style: { lineHeight: "140%" } },
            "H",
            createElement(Sub, null, "2"),
            "O + x",
            createElement(Sup, null, "2"),
            " ",
            createElement(Span, { style: { baselineShift: "15%" } }, "s"),
          ),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360, theme: embeddedTheme }).append(
      slide({ id: "fonts" }).append(
        text(
          [
            paragraph([
              "Theme ",
              span("Embedded", {
                style: { fontFamily: jostFont, fontWeight: "bold" },
              }),
            ]),
            paragraph(
              [
                "H",
                sub("2"),
                "O + x",
                sup("2"),
                " ",
                span("s", { style: { baselineShift: "15%" } }),
              ],
              { style: { lineHeight: "140%" } },
            ),
          ],
          {
            id: "rich-font",
            name: "RichFont",
            style: {
              position: "absolute",
              left: 32,
              top: 32,
              width: 360,
              height: 64,
              fontFamily: "minor",
              fontSize: "20pt",
              color: "#1E293B",
            },
          },
        ),
      ),
    );
  },
  assert({ validation, preview }) {
    assert.equal(validation.slides.length, 1);
    assert.deepEqual(preview.pages[0]?.errors, []);
    assert.ok(preview.pages[0]?.svg?.includes("<svg"));
  },
};

const placeholderScenarioLayout = defineSlideLayout({
  id: "section-heading",
  name: "Section Heading",
  type: "title",
  preserve: true,
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 48,
        top: 36,
        width: 544,
        height: 64,
        fontFamily: jostFont,
        fontSize: "32pt",
        color: "#0F172A",
      },
    },
  },
});

export const textPlaceholderRoundtripScenario: CapabilityScenario = {
  id: "mechanism-text-placeholder-roundtrip",
  capability: "text",
  description:
    "Dual-author 3-way 32pt bound placeholder scenario verifying differential OOXML emission, layout inheritance, and roundtrip.",
  visualCheckpoints: [
    "Slide 1 renders layout-inherited 32pt title placeholder and free 32pt text box; Slide 2 renders locally overridden 32pt crimson title.",
  ],
  nativeCheckpoints: [
    "Both initial and roundtrip PPTX omit <a:xfrm> via <p:spPr/> on bound placeholders and omit/emit sz='3200' strictly by local declaration.",
  ],
  emitOptions: { embedFonts: "subset" },
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        { id: "m-ph", name: "Placeholder Master", preserve: true },
        createElement(SlideLayout, { layout: placeholderScenarioLayout }),
      ),
      createElement(
        Slide,
        {
          id: "ph-inherited",
          layout: placeholderScenarioLayout,
          placeholders: { title: "Inherited 32pt" },
        },
        createElement(
          Text,
          {
            id: "free-32",
            name: "Free 32pt",
            style: {
              position: "absolute",
              left: 48,
              top: 136,
              width: 400,
              height: 56,
              fontFamily: jostFont,
              fontSize: "32pt",
              color: "#334155",
            },
          },
          "Free 32pt",
        ),
      ),
      createElement(Slide, {
        id: "ph-override",
        layout: placeholderScenarioLayout,
        placeholders: {
          title: createElement(
            Text,
            { style: { fontSize: "32pt", color: "#CC0000" } },
            "Explicit 32pt",
          ),
        },
      }),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({
        id: "m-ph",
        name: "Placeholder Master",
        preserve: true,
      }).append(slideLayout(placeholderScenarioLayout)),
      slide({
        id: "ph-inherited",
        layout: placeholderScenarioLayout,
        placeholders: { title: "Inherited 32pt" },
      }).append(
        text("Free 32pt", {
          id: "free-32",
          name: "Free 32pt",
          style: {
            position: "absolute",
            left: 48,
            top: 136,
            width: 400,
            height: 56,
            fontFamily: jostFont,
            fontSize: "32pt",
            color: "#334155",
          },
        }),
      ),
      slide({
        id: "ph-override",
        layout: placeholderScenarioLayout,
        placeholders: {
          title: text("Explicit 32pt", {
            style: { fontSize: "32pt", color: "#CC0000" },
          }),
        },
      }),
    );
  },
  assert({ validation }) {
    assert.equal(validation.slides.length, 2);
    assert.equal(validation.slides[0]?.objects.length, 2);
    assert.equal(validation.slides[1]?.objects.length, 1);
  },
};

export const textMechanismVerifications = {
  "text-box": {
    scenario: textBoxRoundtripScenario,
    assertNative({ stage, validation, pptx }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.presentation.widthEmu, 640 * 9525);
      assert.equal(validation.presentation.heightEmu, 360 * 9525);
      assert.equal(validation.slides.length, 2);
      const s = validation.slides[0]!;
      assert.equal(s.id, "text-roundtrip");
      assert.equal(s.objects.length, 2);

      const headline = s.objects[0]!;
      assert.equal(headline.name, "Headline");
      assert.deepEqual(headline.boxEmu, {
        x: 32 * 9525,
        y: 28 * 9525,
        width: 320 * 9525,
        height: 48 * 9525,
      });
      assert.equal(headline.text?.text, "Imported Headline");
      assert.equal(headline.text?.paragraphs[0]?.runs[0]?.fontSizePt, 24);
      assert.equal(headline.text?.paragraphs[0]?.runs[0]?.color, "#111827");

      const caption = s.objects[1]!;
      assert.equal(caption.name, "Caption");
      assert.deepEqual(caption.boxEmu, {
        x: 32 * 9525,
        y: 96 * 9525,
        width: 320 * 9525,
        height: 64 * 9525,
      });
      assert.equal(caption.text?.text, "Roundtrip Body Text");
      assert.equal(caption.text?.paragraphs[0]?.alignment, "ctr");
      assert.equal(caption.text?.paragraphs[0]?.runs[0]?.fontSizePt, 14);

      const archive = unzipSync(pptx);
      const slideXml = strFromU8(archive["ppt/slides/slide2.xml"]!);
      const notesPart = Object.keys(archive).find((name) =>
        /^ppt\/notesSlides\/notesSlide\d+\.xml$/u.test(name),
      );
      assert.ok(notesPart, JSON.stringify(Object.keys(archive)));
      const notesXml = strFromU8(archive[notesPart]!);
      const chartXml = strFromU8(archive["ppt/charts/chart1.xml"]!);
      assert.match(
        slideXml,
        /<a:rPr[^>]*><a:ln><a:noFill\/><\/a:ln>(?:<a:ea[^>]*\/>)?<\/a:rPr><a:t[^>]*>Inherited Gradient<\/a:t>/u,
      );
      assert.match(
        slideXml,
        /<a:rPr[^>]*><a:ln w="19050">.*?<\/a:ln><a:gradFill.*?<a:t[^>]*>Radial Shape<\/a:t>/u,
      );
      assert.match(
        slideXml,
        /<a:rPr[^>]*><a:ln w="19050">.*?<\/a:ln><a:gradFill.*?<a:t[^>]*>Inherited Box<\/a:t>/u,
      );
      assert.match(
        slideXml,
        /<a:tc><a:txBody>.*?<a:rPr[^>]*><a:ln w="19050">.*?<\/a:ln><a:gradFill.*?<a:t[^>]*>Single Run Cell<\/a:t>/u,
      );
      assert.match(
        notesXml,
        /<a:rPr[^>]*><a:ln w="19050">.*?<\/a:ln><a:gradFill.*?<a:t[^>]*>Styled Notes<\/a:t>/u,
      );
      assert.match(
        chartXml,
        /<c:legend>.*?<c:txPr>.*?<a:defRPr[^>]*><a:ln><a:noFill\/><\/a:ln><a:gradFill/u,
      );
      assert.match(
        chartXml,
        /<c:dLbls>.*?<a:defRPr[^>]*><a:ln w="9525">.*?<a:prstDash val="sysDot"\/>.*?<\/a:ln><a:gradFill/u,
      );
      assert.match(
        chartXml,
        /<c:dLbl>.*?<a:defRPr[^>]*><a:ln><a:noFill\/><\/a:ln><a:gradFill.*?<a:lin/u,
      );
      assert.match(
        chartXml,
        /<c:dLbls>.*?<a:defRPr[^>]*><a:ln w="14288">.*?<a:prstDash val="dash"\/>.*?<\/a:ln><a:gradFill.*?<a:lin/u,
      );
    },
    assertPaint({ initial, roundtrip }) {
      for (const preview of [initial, roundtrip]) {
        assert.equal(preview.pages.length, 2);
        const page = preview.pages[1]!;
        assert.deepEqual(page.errors, []);
        assert.ok(page.svg !== undefined);
        assert.match(
          page.svg,
          /<linearGradient [^>]*gradientUnits="userSpaceOnUse"/u,
        );
        assert.match(
          page.svg,
          /<radialGradient [^>]*gradientUnits="userSpaceOnUse"/u,
        );
        assert.match(page.svg, /stroke-width="2" stroke-dasharray="8 6"/u);
        const definitions = [
          ...page.svg.matchAll(/<(?:linear|radial)Gradient id="([^"]+)"/gu),
        ].map((match) => match[1]!);
        assert.equal(new Set(definitions).size, definitions.length);
        const chartsWithGradient = new Set(
          definitions.flatMap(
            (id) => /^rp-chart-clip-2-([0-9]+)-/u.exec(id)?.[1] ?? [],
          ),
        );
        assert.equal(chartsWithGradient.size, 2);
      }
    },
  } satisfies MechanismVerificationEntry<typeof textBoxMechanism>,
  "text-field-slidenum": {
    scenario: textFieldSlideNumRoundtripScenario,
    assertNative({ stage, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.slides.length, 2);
      assert.equal(
        validation.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs[1]?.field,
        "slidenum",
      );
      assert.equal(
        validation.slides[1]?.objects[0]?.text?.paragraphs[0]?.runs[1]?.field,
        "slidenum",
      );
      assert.equal(
        validation.slides[1]?.objects[0]?.text?.paragraphs[0]?.runs[1]?.text,
        "2",
      );
    },
    assertPaint({ initial, roundtrip }) {
      for (const preview of [initial, roundtrip]) {
        assert.equal(preview.pages.length, 2);
        for (const page of preview.pages) {
          assert.deepEqual(page.errors, []);
          assert.ok(page.svg?.includes("<svg"));
        }
      }
    },
  } satisfies MechanismVerificationEntry<typeof textFieldSlideNumMechanism>,
  "text-field-datetime": {
    scenario: dynamicDateRoundtripScenario,
    assertNative({ validation, pptx }) {
      assertDynamicDateFields(validation);
      const slideXml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      const field =
        /<a:fld\b[^>]*type="datetime13"[^>]*>[\s\S]*?<\/a:fld>/u.exec(
          slideXml,
        )?.[0];
      assert.ok(field);
      assert.match(field, /<a:ln\b/u);
      assert.match(field, /<a:gradFill\b/u);
    },
    assertPaint({ initial, roundtrip }) {
      assert.deepEqual(initial.pages[0]?.errors, []);
      assert.ok(initial.pages[0]?.svg?.includes("<svg"));
      assert.deepEqual(roundtrip.pages[0]?.errors, []);
      assert.equal(roundtrip.pages[0]?.svg, initial.pages[0]?.svg);
    },
  } satisfies MechanismVerificationEntry<typeof textFieldDateTimeMechanism>,
  "embedded-font": {
    scenario: embeddedFontRoundtripScenario,
    async assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      const entries = unzipSync(pptx);
      const fontEntries = Object.keys(entries).filter(
        (key) => key.startsWith("ppt/fonts/") && key.endsWith(".fntdata"),
      );
      assert.ok(fontEntries.length >= 2, `${stage} expected embedded .fntdata`);
      const presXml = strFromU8(entries["ppt/presentation.xml"]!);
      assert.match(presXml, /embedTrueTypeFonts="1"/u);
      assert.match(presXml, /<p:embeddedFontLst>/u);
      assert.match(
        presXml,
        /<p:font typeface="Jost\*" panose="00000000000000000000" pitchFamily="2" charset="0"\/>/u,
      );
      const slideXml = strFromU8(entries["ppt/slides/slide1.xml"]!);
      assert.match(slideXml, /typeface="\+mn-lt"/u);

      if (stage === "initial") {
        const fontPath = fontEntries[0]!;
        const original = entries[fontPath]!;
        const truncated = new Uint8Array(
          original.subarray(0, original.length - 16),
        );
        const header = new DataView(
          truncated.buffer,
          truncated.byteOffset,
          truncated.byteLength,
        );
        const originalHeader = new DataView(
          original.buffer,
          original.byteOffset,
          original.byteLength,
        );
        header.setUint32(0, truncated.byteLength, true);
        header.setUint32(4, originalHeader.getUint32(4, true) - 16, true);
        const imported = await importPptx(
          zipSync({ ...entries, [fontPath]: truncated }),
        );
        assert.ok(
          imported.report.diagnostics.some(
            (diagnostic) =>
              diagnostic.code === "corrupt-part" &&
              diagnostic.location.part === fontPath &&
              diagnostic.disposition === "omitted",
          ),
          "truncated .fntdata must report a corrupt-part omission",
        );
        const editable = await resolve(imported.document);
        assert.ok(
          editable.report.slides[0]?.objects.some((object) =>
            object.text?.includes("Theme"),
          ),
          "truncated .fntdata must keep editable text",
        );
      }
    },
  } satisfies MechanismVerificationEntry<typeof embeddedFontMechanism>,
  "text-placeholder": {
    scenario: textPlaceholderRoundtripScenario,
    assertNative({ stage, pptx, validation }) {
      assert.equal(validation.errors.length, 0, `${stage} validation errors`);
      assert.equal(validation.slides.length, 2);
      const s1Title = validation.slides[0]?.objects[0];
      const s1Free = validation.slides[0]?.objects[1];
      const s2Title = validation.slides[1]?.objects[0];
      assert.equal(s1Title?.placeholder?.type, "title");
      assert.equal(s1Title?.hasLocalTransform, false);
      assert.deepEqual(s1Title?.boxEmu, {
        x: 48 * 9525,
        y: 36 * 9525,
        width: 544 * 9525,
        height: 64 * 9525,
      });
      assert.equal(s1Free?.text?.text, "Free 32pt");
      assert.equal(s2Title?.placeholder?.type, "title");
      assert.equal(s2Title?.hasLocalTransform, false);

      const entries = unzipSync(pptx);
      const slide1Xml = strFromU8(entries["ppt/slides/slide1.xml"]!);
      const slide2Xml = strFromU8(entries["ppt/slides/slide2.xml"]!);
      assert.match(slide1Xml, /<p:spPr\/>/u);
      assert.match(slide1Xml, /<p:ph type="title"\/>/u);
      // Slide 1 title placeholder omits sz="3200", while Slide 1 free text emits sz="3200".
      const slide1TitleXml = slide1Xml.split("<p:sp>")[1] ?? "";
      assert.doesNotMatch(slide1TitleXml, /sz="3200"/u);
      assert.match(slide2Xml, /<p:spPr\/>/u);
      assert.match(slide2Xml, /sz="3200"/u);
      assert.match(slide2Xml, /val="CC0000"/u);
    },
    assertPaint({ initial, roundtrip }) {
      for (const preview of [initial, roundtrip]) {
        assert.equal(preview.pages.length, 2);
        for (const page of preview.pages) {
          assert.deepEqual(page.errors, []);
          assert.ok(page.svg?.includes("<svg"));
        }
      }
    },
  } satisfies MechanismVerificationEntry<typeof textPlaceholderMechanism>,
} satisfies ExhaustiveMechanismVerificationMap<
  | typeof textBoxMechanism
  | typeof textPlaceholderMechanism
  | typeof textFieldSlideNumMechanism
  | typeof textFieldDateTimeMechanism
  | typeof embeddedFontMechanism
>;
