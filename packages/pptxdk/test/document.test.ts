import assert from "node:assert/strict";
import { getEventListeners } from "node:events";
import { readFileSync } from "node:fs";

import {
  resolve,
  createMorphScope,
  font,
  type BarColumnChartSeries,
  type ChartTrendline,
  type LinearGradient,
} from "@officedk/pptxdk";
import {
  box,
  chart,
  deck,
  paragraph,
  slide,
  slideNumber,
  span,
  text,
} from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

const jostBook = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url)),
);

describe("public document authoring entry", () => {
  it("reads chart series getters when taking declaration values", async () => {
    let reads = 0;
    let trendlineTypeReads = 0;
    const sourceValues = [1, 2];
    const sourceTrendline = {
      get type(): "linear" {
        trendlineTypeReads += 1;
        return "linear";
      },
    } satisfies ChartTrendline;
    const sourceSeries = {
      name: "Observed",
      get values() {
        reads += 1;
        return sourceValues;
      },
      trendlines: [sourceTrendline],
    } satisfies BarColumnChartSeries;
    const node = chart({
      id: "getter-series",
      style: {
        position: "absolute",
        left: 0,
        top: 0,
        width: 400,
        height: 260,
      },
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [sourceSeries],
        },
      ],
    });
    const dataSeries = {
      name: "Data property",
      values: [7, 8],
    } satisfies BarColumnChartSeries;
    const dataNode = chart({
      id: "data-series",
      style: {
        position: "absolute",
        left: 480,
        top: 0,
        width: 400,
        height: 260,
      },
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [dataSeries],
        },
      ],
    });
    sourceValues[0] = 9;
    sourceSeries.name = "Changed outside";
    dataSeries.values[0] = 70;

    const document = deck({ width: 960, height: 320 }).append(
      slide({ id: "getter-values" }).append(node, dataNode),
    );
    const result = await resolve(document);
    const firstReport = structuredClone(result.report);
    const firstLocator = result.slide("getter-values").get("getter-series");
    const firstQuery = structuredClone({
      id: firstLocator.id,
      kind: firstLocator.kind,
      path: firstLocator.path,
      box: firstLocator.box,
      bounds: firstLocator.bounds,
      objects: firstLocator.objects,
    });

    assert.equal(reads, 1);
    assert.equal(trendlineTypeReads, 1);
    let updateReads = 0;
    const updatedValues = [3, 4];
    const updatedSeries = {
      name: "Updated",
      get values() {
        updateReads += 1;
        return updatedValues;
      },
    } satisfies BarColumnChartSeries;
    node.set({
      groups: [
        {
          kind: "column",
          data: { kind: "shared-categories", categories: ["A", "B"] },
          series: [updatedSeries],
        },
      ],
    });
    updatedValues[0] = 8;
    updatedSeries.name = "Changed after set";
    await resolve(document);

    assert.equal(updateReads, 1);
    assert.deepEqual(result.report, firstReport);
    const currentLocator = result.slide("getter-values").get("getter-series");
    assert.deepEqual(
      {
        id: currentLocator.id,
        kind: currentLocator.kind,
        path: currentLocator.path,
        box: currentLocator.box,
        bounds: currentLocator.bounds,
        objects: currentLocator.objects,
      },
      firstQuery,
    );
  });

  it("takes nested getter and class style values at declaration time", async () => {
    let getterReads = 0;
    let sourceColor: `#${string}` = "#AA0000";
    const getterStyle = {
      position: "absolute" as const,
      left: 0,
      top: 0,
      width: 300,
      height: 40,
      get color(): `#${string}` {
        getterReads += 1;
        return sourceColor;
      },
      fontSize: 18,
    };
    class StyleConfig {
      position = "absolute" as const;
      left = 0;
      top = 50;
      width = 300;
      height = 40;
      color: `#${string}` = "#00AA00";
      fontSize = 18;
    }
    const classStyle = new StyleConfig();
    const document = deck({ width: 480, height: 320 }).append(
      slide({ id: "style-values" }).append(
        text("Getter style", {
          id: "getter-style",
          style: getterStyle,
        }),
        text("Class style", {
          id: "class-style",
          style: classStyle,
        }),
      ),
    );
    sourceColor = "#0000FF";
    classStyle.color = "#0000FF";
    const result = await resolve(document);

    assert.equal(getterReads, 1);
    assert.equal(result.report.slides[0]?.objects.length, 2);
  });

  it("accepts record-shaped class props as rich-text factory configuration", async () => {
    class TextOptions {
      id = "class-props";
      style = {
        position: "absolute" as const,
        left: 0,
        top: 0,
        width: 300,
        height: 40,
        color: "#AA0000" as const,
      };
    }

    const document = deck({ width: 480, height: 320 }).append(
      slide({ id: "class-props" }).append(
        text("Hello", new TextOptions()),
        text("Hello", {
          id: "plain-props",
          style: {
            position: "absolute",
            left: 0,
            top: 50,
            width: 300,
            height: 40,
            color: "#AA0000",
          },
        }),
      ),
    );
    const result = await resolve(document);

    assert.equal(result.report.slides[0]?.objects.length, 2);
  });

  it("creates common nodes, builds them through the formal build, and keeps old build results immutable", async () => {
    const title = text("Initial title").style({
      position: "absolute",
      left: 0,
      top: 0,
      width: 720,
      height: 40,
    });
    assert.equal(title.style({ fontSize: 28, color: "#123456" }), title);
    const body = text("Body copy").style({
      position: "absolute",
      left: 0,
      top: 0,
      width: 720,
      height: 32,
    });
    const card = box()
      .style({
        display: "flex",
        flexDirection: "column",
        gap: 12,
        padding: 16,
        width: 800,
      })
      .append(title, body);
    const cover = slide({ id: "cover" }).append(card);
    const document = deck({ width: 960, height: 540 }).append(cover);

    const first = await resolve(document);
    assert.equal(first.report.slides[0]?.id, "cover");
    assert.deepEqual(
      first.report.slides[0]?.objects.map(({ text: value }) => value),
      ["Initial title", "Body copy"],
    );

    title.content("Revised title");
    const second = await resolve(document);
    assert.deepEqual(
      second.report.slides[0]?.objects.map(({ text: value }) => value),
      ["Revised title", "Body copy"],
    );
    assert.deepEqual(
      first.report.slides[0]?.objects.map(({ text: value }) => value),
      ["Initial title", "Body copy"],
    );
  });

  it("enforces single parents, explicit same-document moves, removal, and document ownership", async () => {
    const first = box({ id: "first" }).style({
      background: "#FFFFFF",
      width: 120,
      height: 40,
    });
    const second = box({ id: "second" }).style({
      background: "#FFFFFF",
      width: 120,
      height: 40,
    });
    const slideA = slide({ id: "a" }).append(first);
    const slideB = slide({ id: "b" }).append(second);
    const document = deck({ width: 960, height: 540 }).append(slideA, slideB);
    const otherSlide = slide({ id: "other" });
    const other = deck({ width: 960, height: 540 }).append(otherSlide);

    assert.throws(() => slideA.append(first), /already attached/u);
    assert.throws(
      () => slideB.append(first),
      /already attached|another document/u,
    );
    assert.throws(() => document.append(slideA), /already attached/u);

    slideA.remove();
    assert.throws(() => other.append(slideA), /another document/u);
    document.append(slideA);

    first.remove();
    assert.throws(() => otherSlide.append(first), /another document/u);
    assert.throws(() => first.moveTo(otherSlide), /another document/u);
    slideA.append(first);

    const moved = box({ id: "moved" }).style({
      background: "#FFFFFF",
      width: 80,
      height: 30,
    });
    slideA.append(moved);
    assert.equal(moved.moveTo(slideB), moved);
    const movedResult = await resolve(document);
    const movedSlideB = movedResult.report.slides.find(({ id }) => id === "b");
    const movedSlideA = movedResult.report.slides.find(({ id }) => id === "a");
    assert.ok(
      movedSlideB?.objects.some(({ authorId: testId }) => testId === "moved"),
    );
    assert.ok(
      movedSlideA?.objects.every(({ authorId: testId }) => testId !== "moved"),
    );

    moved.moveTo(slideA, first);
    const reordered = await resolve(document);
    assert.deepEqual(
      reordered.report.slides
        .find(({ id }) => id === "a")
        ?.objects.map(({ authorId: testId }) => testId),
      ["moved", "first"],
    );

    const parent = box();
    const child = box();
    parent.append(child);
    assert.throws(() => parent.moveTo(child), /own descendant/u);
    assert.throws(() => moved.moveTo(slideA, box()), /direct child/u);
    moved.remove();
    assert.throws(() => moved.moveTo(otherSlide), /another document/u);
    assert.equal(slideA.append(moved), slideA);
    assert.deepEqual(
      (await resolve(document)).report.slides
        .find(({ id }) => id === "a")
        ?.objects.map(({ authorId: testId }) => testId),
      ["first", "moved"],
    );
  });

  it("copies style, theme, font, and byte inputs while preserving local style inheritance", async () => {
    const sourceFontBytes = new Uint8Array(jostBook);
    const themeFont = font(
      "Document Metric",
      [{ weight: 400, data: sourceFontBytes }],
      { substitute: true },
    );
    const colors: { accent1: `#${string}` } = { accent1: "#112233" };
    const stops: { color: `#${string}`; position: number }[] = [
      { color: "#AA0000", position: 0 },
      { color: "#00AA00", position: 1 },
    ];
    const gradient: LinearGradient = {
      type: "linear-gradient",
      angle: 0,
      stops,
    };
    const boxStyle: {
      background: LinearGradient;
      width: number;
      height: number;
      color: `#${string}`;
      fontSize: number;
    } = {
      background: gradient,
      width: 600,
      height: 200,
      color: "#C00000",
      fontSize: 20,
    };
    const parent = box({ style: boxStyle });
    const child = text("Measured body").style({
      width: 300,
      height: "auto",
    });
    const linkTarget = { url: "https://example.test/original" };
    child.set({ link: linkTarget });
    parent.append(child);
    const document = deck({
      width: 960,
      height: 540,
      theme: { colors, fonts: { minor: themeFont } },
    }).append(slide({ id: "values" }).append(parent));

    sourceFontBytes[0] = 0;
    themeFont.faces![0]!.data![0] = 0;
    colors.accent1 = "#445566";
    stops[0]!.color = "#0000FF";
    boxStyle.color = "#0000FF";
    linkTarget.url = "https://example.test/mutated";

    const first = await resolve(document);
    const textObject = first.report.slides[0]?.objects.find(
      ({ kind }) => kind === "text",
    );
    assert.ok(textObject !== undefined);
    assert.ok(
      (textObject.box?.height ?? 0) > 0,
      "content-sized text should use the copied font bytes",
    );
    assert.equal(textObject.link, "url:https://example.test/original");

    child.style({ color: "#00AA00" });
    child.style({ color: undefined });

    const replacement: LinearGradient = {
      type: "linear-gradient",
      angle: 90,
      stops: [
        { color: "#BBCCDD", position: 0 },
        { color: "#DDCCBB", position: 1 },
      ],
    };
    parent.style({ background: replacement });
    await resolve(document);

    parent.style({ padding: [40, 10, 10, 10] });
    const padded = await resolve(document);
    const paddedText = padded.report.slides[0]?.objects.find(
      ({ kind }) => kind === "text",
    );
    parent.style({ padding: [5, 10, 10, 10] });
    const tighter = await resolve(document);
    const tighterText = tighter.report.slides[0]?.objects.find(
      ({ kind }) => kind === "text",
    );
    assert.ok(
      (paddedText?.box?.y ?? 0) > (tighterText?.box?.y ?? Number.MAX_VALUE),
      "padding arrays should replace rather than merge",
    );

    const exposed = document.props["theme"] as {
      readonly fonts: {
        readonly minor: {
          readonly faces?: readonly { readonly data?: Uint8Array }[];
        };
      };
    };
    const exposedBytes = exposed.fonts.minor.faces?.[0]?.data;
    assert.ok(exposedBytes !== undefined);
    exposedBytes[0] = 0;
    assert.ok(Object.isFrozen(document.props));
    assert.ok(Object.isFrozen(document.children));
  });

  it("uses measured text at the build call time and keeps the cancellation contract", async () => {
    const themeFont = font(
      "Document Metric",
      [{ weight: 400, data: new Uint8Array(jostBook) }],
      { substitute: true },
    );
    const title = text("Short").style({
      width: 120,
      height: "auto",
      fontSize: 20,
    });
    const document = deck({
      width: 960,
      height: 540,
      theme: { fonts: { minor: themeFont } },
    }).append(slide({ id: "timing" }).append(title));

    const firstPromise = resolve(document);
    title.content("A much longer heading that wraps onto several lines");
    const first = await firstPromise;
    const firstHeight = first.report.slides[0]?.objects[0]?.box?.height ?? 0;

    const second = await resolve(document);
    const secondHeight = second.report.slides[0]?.objects[0]?.box?.height ?? 0;
    assert.ok(secondHeight > firstHeight);

    title.content("Third revision");
    assert.equal(first.slide("timing").id, "timing");

    const controller = new AbortController();
    const reason = new Error("caller cancelled");
    controller.abort(reason);
    await assert.rejects(
      resolve(document, { signal: controller.signal }),
      (error: unknown) => error === reason,
    );
    assert.equal(getEventListeners(controller.signal, "abort").length, 0);

    const late = new AbortController();
    const completed = await resolve(document, { signal: late.signal });
    late.abort(new Error("late cancellation"));
    assert.equal(completed.report.slides[0]?.id, "timing");
    assert.equal(getEventListeners(late.signal, "abort").length, 0);
  });

  it("builds paragraphs, spans, slide-number fields, and repeated morph handles", async () => {
    const scope = createMorphScope();
    const hero = scope.handle("hero");
    const morphStyle = {
      background: "#FFFFFF" as const,
      width: 80,
      height: 30,
    };
    const numbered = text(
      paragraph("One"),
      paragraph([span("Two").style({ color: "#C00000" }), slideNumber()]),
    ).style({ position: "absolute", left: 0, top: 0, width: 400, height: 80 });
    const footer = text("Page ", slideNumber()).style({
      position: "absolute",
      left: 0,
      top: 100,
      width: 200,
      height: 24,
    });
    const document = deck({ width: 960, height: 540 }).append(
      slide({ id: "first" }).append(box({ morphKey: hero, style: morphStyle })),
      slide({ id: "second" }).append(
        box({ morphKey: hero, style: morphStyle }),
        numbered,
        footer,
      ),
    );

    const result = await resolve(document);
    assert.equal(
      result.report.slides[1]?.objects.find(({ kind }) => kind === "text")
        ?.text,
      "One\nTwo2",
    );
    assert.ok(
      result.report.slides[1]?.objects.some(({ text }) => text === "Page 2"),
    );
    const names = result.report.slides.flatMap(({ objects }) =>
      objects.filter(({ kind }) => kind === "shape").map(({ name }) => name),
    );
    assert.equal(names.length, 2);
    assert.equal(names[0], names[1]);
    assert.equal(names[0], "!!hero");
  });
});
