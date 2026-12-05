import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import { font } from "@pptxdk/core/document";
import {
  deck,
  linearGradient,
  paragraph,
  slide,
  span,
  sub,
  sup,
  text,
} from "@pptxdk/core/document";
import { BuildError } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { createElement } from "react";
import { describe, it } from "vitest";

import { P, SlideNumber, Span, Text } from "../../../adapters.ts";
import { Deck, Slide, expandDocument } from "../../../adapters.ts";

const resolveAll = createResolver(documentCapabilities);

describe("Text author schema and resolved contract", () => {
  it("resolves valid textList, paragraphStyle, runStyle, and insets across public JSX and resolver boundaries", async () => {
    const validDoc = await expandDocument(
      createElement(
        Deck,
        { width: 480, height: 270 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(
            Text,
            {
              id: "ok",
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 240,
                height: 140,
                padding: 10,
                paddingLeft: 20,
              },
            },
            createElement(
              P,
              {
                style: {
                  align: "center",
                  lineHeight: "24pt",
                  spacingAfter: 8,
                  fontSize: "32pt",
                  fontFamily: "minor",
                  list: { type: "bullet", character: "•", level: 2 },
                },
              },
              createElement(
                Span,
                {
                  style: {
                    fontSize: 32,
                    fontFamily: "major",
                    letterSpacing: 1.5,
                    textDecoration: "underline",
                    textTransform: "uppercase",
                    lang: "en-US",
                  },
                },
                "Run",
              ),
            ),
            createElement(
              P,
              {
                style: {
                  list: {
                    type: "number",
                    style: "arabicPeriod",
                    startAt: 3,
                    level: 1,
                  },
                },
              },
              "Page ",
              createElement(SlideNumber, null),
            ),
          ),
        ),
      ),
    );

    const resolution = await resolveAll(validDoc);
    assert.equal(resolution.slides.length, 1);
  });

  it("maps invalid list, run/paragraph style, insets, SlideNumber children, and font options onto typed errors", async () => {
    const invalidCases = [
      {
        label: "multi-char bullet",
        code: "invalid-style",
        el: createElement(
          P,
          { style: { list: { type: "bullet", character: "ab" } } },
          "bad",
        ),
      },
      {
        label: "zero number startAt",
        code: "invalid-style",
        el: createElement(
          P,
          { style: { list: { type: "number", startAt: 0 } } },
          "bad",
        ),
      },
      {
        label: "verticalAlign on Paragraph",
        code: "unknown-prop",
        el: createElement(
          P,
          { style: { verticalAlign: "top" } as never },
          "bad",
        ),
      },
      {
        label: "align on Span",
        code: "unknown-prop",
        el: createElement(
          P,
          null,
          createElement(
            Span,
            // @ts-expect-error -- align is invalid on Span.style
            { style: { align: "center" } },
            "bad span",
          ),
        ),
      },
      {
        label: "children on SlideNumber",
        code: "invalid-structure",
        el: createElement(SlideNumber, null, "child"),
      },
    ] as const;

    for (const item of invalidCases) {
      const doc = await expandDocument(
        createElement(
          Deck,
          { width: 480, height: 270 },
          createElement(
            Slide,
            { id: "s1" },
            createElement(
              Text,
              {
                id: "bad",
                style: {
                  position: "absolute",
                  left: 10,
                  top: 10,
                  width: 200,
                  height: 40,
                },
              },
              item.el,
            ),
          ),
        ),
      );
      await assert.rejects(
        async () => resolveAll(doc),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some((d) => d.code === item.code),
        `${item.label} should fail with ${item.code}`,
      );
    }

    const badPaddingDoc = await expandDocument(
      createElement(
        Deck,
        { width: 480, height: 270 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(
            Text,
            {
              id: "bad-pad",
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 200,
                height: 40,
                padding: -2,
              },
            },
            "bad padding",
          ),
        ),
      ),
    );
    await assert.rejects(
      async () => resolveAll(badPaddingDoc),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((d) => d.code === "invalid-style"),
    );

    assert.throws(
      // @ts-expect-error -- substitute must be boolean
      () => font("Jost*", [], { substitute: "yes" }),
      TypeError,
    );
  });

  it("rejects invalid text gradient stops and outline widths", async () => {
    for (const style of [
      { color: linearGradient(90, "#001122") },
      {
        color: linearGradient(
          90,
          { color: "#001122", position: -0.1 },
          "#335566",
        ),
      },
      { textStroke: { color: "#001122", width: -1 } },
      { textStroke: { color: "#001122", width: 2500 } },
    ]) {
      const doc = deck({ width: 320, height: 180 }).append(
        slide({ id: "bad" }).append(
          text("Invalid effects", {
            id: "t-bad",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 100,
              height: 40,
              ...(style as unknown as Record<string, unknown>),
            },
          }),
        ),
      );
      await assert.rejects(
        async () => resolveAll(doc),
        (error: unknown) => error instanceof BuildError,
      );
    }
  });

  it("accepts DrawingML font size boundaries and rejects values outside the serialization range", async () => {
    for (const fontSize of [0.1, "6000pt"] as const) {
      const badDoc = deck({ width: 320, height: 180 }).append(
        slide({ id: "bad" }).append(
          text("Bad size", {
            id: "t-bad",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 120,
              height: 60,
              fontSize: fontSize as never,
            },
          }),
        ),
      );
      await assert.rejects(
        async () => resolveAll(badDoc),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some((d) => d.code === "invalid-style"),
      );
    }
    for (const fontSize of ["1pt", "4000pt"] as const) {
      const doc = deck({ width: 320, height: 180 }).append(
        slide({ id: "ok" }).append(
          text("Boundary size", {
            id: "t-ok",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 120,
              height: 60,
              fontSize,
            },
          }),
        ),
      );
      const resolution = await resolveAll(doc);
      assert.equal(resolution.slides.length, 1);
    }
  });

  it("rejects invalid proportional lineHeight and baselineShift declarations", async () => {
    for (const badLineHeight of ["0%", "-20%", "13201%", "1.5"] as const) {
      const badDoc = deck({ width: 320, height: 180 }).append(
        slide({ id: "bad" }).append(
          text(
            [
              paragraph("Bad", {
                style: { lineHeight: badLineHeight as never },
              }),
            ],
            {
              id: "t-bad",
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 100,
                height: 40,
              },
            },
          ),
        ),
      );
      await assert.rejects(
        async () => resolveAll(badDoc),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some((d) => d.code === "invalid-style"),
      );
    }

    for (const badRun of [
      span("zero", { style: { baselineShift: "0%" } }),
      span("negzero", { style: { baselineShift: "-0%" } }),
      span("tiny", { style: { baselineShift: "0.0001%" } }),
      sup("conflict", { style: { baselineShift: "-10%" } }),
      sub("conflict", { style: { baselineShift: "30%" } }),
      sup(sub("nested-conflict")),
    ]) {
      const badDoc = deck({ width: 320, height: 180 }).append(
        slide({ id: "bad" }).append(
          text([paragraph([badRun])], {
            id: "t-bad",
            style: {
              position: "absolute",
              left: 10,
              top: 10,
              width: 100,
              height: 40,
            },
          }),
        ),
      );
      await assert.rejects(
        async () => resolveAll(badDoc),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some((d) => d.code === "invalid-style"),
      );
    }
  });
});
