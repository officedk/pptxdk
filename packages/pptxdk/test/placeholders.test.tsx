import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { defineSlideLayout, font, resolve } from "@officedk/pptxdk";
import { preview } from "@officedk/pptxdk/preview";
import {
  Deck,
  P,
  Slide,
  SlideLayout,
  SlideMaster,
  Span,
  Text,
} from "@officedk/pptxdk/react";
import {
  deck,
  image,
  paragraph,
  slide,
  slideLayout,
  slideMaster,
  span,
  text,
  type TextNode,
} from "@officedk/pptxdk/vanilla";
import type { ReactNode } from "react";
import { describe, it } from "vitest";

const jostBytes = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url)),
);
const jostBoldBytes = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-700-Bold.ttf", import.meta.url)),
);
const jostFont = font("Jost*", [
  { weight: 400, data: jostBytes },
  { weight: 700, data: jostBoldBytes },
]);
const tinyPng = new Uint8Array(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/n1sAAAAASUVORK5CYII=",
    "base64",
  ),
);

const sectionLayout = defineSlideLayout({
  id: "section",
  name: "Section",
  type: "title",
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 64,
        top: 48,
        width: 832,
        height: 72,
        fontFamily: jostFont,
        fontSize: "32pt",
        color: "#0F172A",
      },
    },
    body: {
      type: "body",
      idx: 1,
      style: {
        position: "absolute",
        left: 64,
        top: 148,
        width: 832,
        height: 300,
        fontFamily: jostFont,
        fontSize: "18pt",
        color: "#334155",
      },
    },
  },
});

const heroPictureLayout = defineSlideLayout({
  id: "hero-pic",
  name: "Hero Picture",
  type: "picTx",
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 40,
        top: 32,
        width: 400,
        height: 64,
        fontFamily: jostFont,
        fontSize: "24pt",
      },
    },
    hero: {
      type: "pic",
      idx: 1,
      style: {
        position: "absolute",
        left: 480,
        top: 40,
        width: 400,
        height: 360,
      },
    },
  },
});

const contentMatrixLayout = defineSlideLayout({
  id: "content-matrix",
  name: "Content Matrix",
  type: "cust",
  placeholders: {
    picSlot: {
      type: "pic",
      idx: 10,
      style: {
        position: "absolute",
        left: 40,
        top: 40,
        width: 200,
        height: 140,
      },
    },
    tableSlot: {
      type: "tbl",
      idx: 11,
      style: {
        position: "absolute",
        left: 260,
        top: 40,
        width: 300,
        height: 140,
      },
    },
    chartSlot: {
      type: "chart",
      idx: 12,
      style: {
        position: "absolute",
        left: 580,
        top: 40,
        width: 320,
        height: 180,
      },
    },
    genericSlot: {
      type: "content",
      idx: 13,
      style: {
        position: "absolute",
        left: 40,
        top: 220,
        width: 400,
        height: 220,
      },
    },
  },
});

const sampleChartGroups = [
  {
    kind: "column" as const,
    data: { kind: "shared-categories" as const, categories: ["Q1", "Q2"] },
    series: [{ name: "Sales", values: [12, 18] }],
  },
];

function SectionSlide(props: {
  readonly id: string;
  readonly heading: string;
  readonly summary: string;
  readonly children?: ReactNode;
}) {
  return (
    <Slide
      id={props.id}
      layout={sectionLayout}
      placeholders={{
        title: props.heading,
        body: props.summary,
      }}
    >
      {props.children}
    </Slide>
  );
}

describe("typed text placeholders and style inheritance", () => {
  it("infers placeholder keys and content types without explicit generics in TSX and vanilla, supports free coexistence and wrapper components", async () => {
    const jsxTree = (
      <Deck width={960} height={540}>
        <SlideMaster id="m1" name="Brand">
          <SlideLayout layout={sectionLayout} />
        </SlideMaster>
        <SectionSlide id="s1" heading="Q3 Overview" summary="Revenue grew 22%">
          <Text
            id="free-note"
            style={{
              position: "absolute",
              left: 64,
              top: 470,
              width: 400,
              height: 32,
              fontFamily: jostFont,
              fontSize: "12pt",
              color: "#64748B",
            }}
          >
            Free canvas note
          </Text>
        </SectionSlide>
        <Slide
          id="s2"
          layout={sectionLayout}
          placeholders={{
            title: <Text style={{ color: "#1D4ED8" }}>Custom JSX Title</Text>,
            body: [
              <P key="p1">
                First <Span style={{ fontWeight: "bold" }}>bullet</Span>
              </P>,
            ],
          }}
        />
      </Deck>
    );

    const s1Vanilla = slide({
      id: "s1",
      layout: sectionLayout,
      placeholders: {
        title: "Q3 Overview",
        body: "Revenue grew 22%",
      },
    }).append(
      text("Free canvas note", {
        id: "free-note",
        style: {
          position: "absolute",
          left: 64,
          top: 470,
          width: 400,
          height: 32,
          fontFamily: jostFont,
          fontSize: "12pt",
          color: "#64748B",
        },
      }),
    );

    const s2Vanilla = slide({
      id: "s2",
      layout: sectionLayout,
      placeholders: {
        title: text("Custom JSX Title", { style: { color: "#1D4ED8" } }),
        body: [
          paragraph([
            "First ",
            span("bullet", { style: { fontWeight: "bold" } }),
          ]),
        ],
      },
    });

    const vanillaDeck = deck({ width: 960, height: 540 }).append(
      slideMaster({ id: "m1", name: "Brand" }).append(
        slideLayout(sectionLayout),
      ),
      s1Vanilla,
      s2Vanilla,
    );

    const titleNode = s1Vanilla.placeholder("title") as TextNode | undefined;
    assert.ok(titleNode !== undefined);
    assert.equal(titleNode.props["placeholder"], "title");

    const jsxResolved = await resolve(jsxTree);
    const vanillaResolved = await resolve(vanillaDeck);
    assert.deepEqual(jsxResolved.report, vanillaResolved.report);

    const jsxPreview = await preview(jsxTree);
    assert.deepEqual(jsxPreview.pages[0]?.errors, []);
    assert.deepEqual(jsxPreview.pages[0]?.placeholders, []);
    assert.deepEqual(jsxPreview.pages[1]?.errors, []);
    assert.deepEqual(jsxPreview.pages[1]?.placeholders, []);
  });

  it("enforces compile-time checks for misspelled keys, wrong content types, and missing layout", () => {
    const checkTypeErrors = () => {
      void (
        <Slide
          id="bad-key-jsx"
          layout={sectionLayout}
          // @ts-expect-error -- misspelled placeholder key must fail tsc
          placeholders={{ titel: "Typo" }}
        />
      );
      void (
        <Slide
          id="bad-type-jsx"
          layout={sectionLayout}
          // @ts-expect-error -- non-text ImageNode is invalid in title placeholder
          placeholders={{ title: image({ src: tinyPng }) }}
        />
      );
      void (
        <Slide
          id="bad-pic-jsx"
          layout={heroPictureLayout}
          // @ts-expect-error -- TextNode or string is invalid in pic placeholder
          placeholders={{ hero: "Not an image" }}
        />
      );
      void (
        <Slide
          id="bad-pic-textnode-jsx"
          layout={heroPictureLayout}
          // @ts-expect-error -- TextNode is invalid in pic placeholder
          placeholders={{ hero: text("Not an image") }}
        />
      );
      void (
        <Slide
          id="bad-tbl-key-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- misspelled table placeholder key must fail tsc
          placeholders={{ tablSlot: <Table columns={[100]} /> }}
        />
      );
      void (
        <Slide
          id="bad-tbl-text-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- string text content is invalid in tbl placeholder
          placeholders={{ tableSlot: "Not a table" }}
        />
      );
      void (
        <Slide
          id="bad-tbl-textnode-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- TextNode is invalid in tbl placeholder
          placeholders={{ tableSlot: text("Not a table") }}
        />
      );
      void (
        <Slide
          id="bad-chart-img-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- ImageNode is invalid in chart placeholder
          placeholders={{ chartSlot: image({ src: tinyPng }) }}
        />
      );
      void (
        <Slide
          id="bad-chart-text-jsx"
          layout={contentMatrixLayout}
          // @ts-expect-error -- string text content is invalid in chart placeholder
          placeholders={{ chartSlot: "Not a chart" }}
        />
      );
      void (
        <Slide
          id="bad-title-chart-jsx"
          layout={sectionLayout}
          // @ts-expect-error -- ChartNode is invalid in title placeholder
          placeholders={{ title: chart({ groups: sampleChartGroups }) }}
        />
      );
      void (
        <Slide
          id="missing-layout-jsx"
          // @ts-expect-error -- placeholders cannot be supplied without layout
          placeholders={{ title: "No layout" }}
        />
      );

      slide({
        id: "bad-key-vanilla",
        layout: sectionLayout,
        // @ts-expect-error -- misspelled placeholder key must fail tsc
        placeholders: { titel: "Typo" },
      });
      slide({
        id: "bad-type-vanilla",
        layout: sectionLayout,
        // @ts-expect-error -- ImageNode is invalid in title placeholder
        placeholders: { title: image({ src: tinyPng }) },
      });
      slide({
        id: "bad-pic-vanilla",
        layout: heroPictureLayout,
        // @ts-expect-error -- string is invalid in pic placeholder
        placeholders: { hero: "Not an image" },
      });
      slide({
        id: "bad-pic-textnode-vanilla",
        layout: heroPictureLayout,
        // @ts-expect-error -- TextNode is invalid in pic placeholder
        placeholders: { hero: text("Not an image") },
      });
      slide({
        id: "bad-tbl-vanilla",
        layout: contentMatrixLayout,
        // @ts-expect-error -- ImageNode is invalid in tbl placeholder
        placeholders: { tableSlot: image({ src: tinyPng }) },
      });
      slide({
        id: "bad-chart-vanilla",
        layout: contentMatrixLayout,
        // @ts-expect-error -- TableNode is invalid in chart placeholder
        placeholders: { chartSlot: table({ columns: [100] }) },
      });
      slide({
        id: "missing-layout-vanilla",
        // @ts-expect-error -- placeholders cannot be supplied without layout
        placeholders: { title: "No layout" },
      });
      void (
        <SlideMaster
          id="bad-master-role-jsx"
          // @ts-expect-error -- non-master placeholder role must fail tsc
          placeholders={{ bad: { type: "obj" } }}
        />
      );
      slideMaster({
        id: "bad-master-role-vanilla",
        // @ts-expect-error -- non-master placeholder role must fail tsc
        placeholders: { bad: { type: "ctrTitle" } },
      });
      void sampleChartGroups;
    };
    void checkTypeErrors;
    assert.ok(true);
  });
});
