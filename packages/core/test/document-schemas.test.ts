import assert from "node:assert/strict";

import { strFromU8, unzipSync } from "fflate";
import { describe, it } from "vitest";

import { mastersCapability } from "#/capabilities/masters/masters.ts";
import { dateTimeAuthorPropsSchema } from "#/capabilities/shared/text-schemas.ts";
import { slideBackgroundCapability } from "#/capabilities/slide-background/slide-background.ts";
import { createCodegen, defineSlideCodegen, expr } from "#/codegen/index.ts";
import { deck, slide, slideLayout, slideMaster } from "#/document/document.ts";
import {
  deckPropsSchema,
  slidePropsSchema,
  type DeckProps,
  type SlideAuthorProps,
} from "#/document/document.ts";
import { createResolver } from "#/document/stages.ts";
import { emit } from "#/emit/index.ts";
import {
  CommonNode,
  createDeckNode,
  createSectionNode,
  createSlideNode,
} from "#/kernel/document.ts";
import {
  BuildError,
  createMorphScope,
  deckCorePropsSchema,
  layoutPlaceholderSpecSchema,
  resourceSourceSchema,
  sectionPropsSchema,
  slideBackgroundSchema,
  slideFooterValueSchema,
  slideNumberValueSchema,
  type LayoutPlaceholderSpec,
  type SectionProps,
  type SlideBackground,
} from "#/kernel/index.ts";
import type { SlideCapabilityModule } from "#/kernel/types.ts";

describe("Slice 3: Deck/Slide/Section schemas, resolve validation, and declaration preservation", () => {
  it("exports DeckProps, SlideProps, SectionProps, and SlideBackground schemas", () => {
    assert.equal(resourceSourceSchema.safeParse("local/bg.png").success, false);
    assert.equal(
      resourceSourceSchema.safeParse(new URL("file:///tmp/bg.png")).success,
      false,
    );
    assert.equal(
      resourceSourceSchema.safeParse(new URL("https://example.test/bg.png"))
        .success,
      false,
    );
    assert.equal(
      resourceSourceSchema.safeParse(new Uint8Array([1, 2, 3])).success,
      true,
    );
    assert.equal(
      slideBackgroundSchema.safeParse({
        image: new URL("https://example.test/bg.png"),
      }).success,
      false,
    );
    assert.equal(
      slideBackgroundSchema.safeParse({ image: "/tmp/bg.png" }).success,
      false,
    );

    const bg: SlideBackground = slideBackgroundSchema.parse({
      image: { externalUrl: "https://example.test/bg.png" },
    });
    assert(
      typeof bg === "object" &&
        "image" in bg &&
        typeof bg.image === "object" &&
        "externalUrl" in bg.image,
    );

    const deckProps: DeckProps = deckPropsSchema.parse({
      width: 960,
      height: 540,
      title: "Quarterly Review",
      style: { fontSize: "32pt", color: "#112233" },
      notesHeaderFooter: {
        header: "Internal Notes",
        dateTime: { format: "datetime1", lang: "zh-CN" },
      },
      handoutHeaderFooter: {
        footer: "Handout Copy",
        pageNumber: true,
      },
    });
    assert.equal(deckProps.style?.fontSize, "32pt");
    assert.equal(deckProps.notesHeaderFooter?.header, "Internal Notes");
    assert.equal(deckProps.handoutHeaderFooter?.pageNumber, true);
    assert.equal(
      deckCorePropsSchema.safeParse({ notesHeaderFooter: { header: "Notes" } })
        .success,
      false,
    );
    assert.equal(
      deckPropsSchema.safeParse({
        notesHeaderFooter: { dateTime: { lang: "bad lang!" } },
      }).success,
      false,
    );
    assert.equal(
      dateTimeAuthorPropsSchema.safeParse({ id: "dt1", format: "datetime2" })
        .success,
      true,
    );
    assert.equal(
      dateTimeAuthorPropsSchema.safeParse({ id: "" }).success,
      false,
    );
    assert.equal(
      dateTimeAuthorPropsSchema.safeParse({ format: "not-a-format" }).success,
      false,
    );

    const slideProps: SlideAuthorProps = slidePropsSchema.parse({
      id: "cover",
      hidden: false,
      style: {
        fontSize: 32,
        display: "flex",
        flexDirection: "column",
        background: bg,
      },
      footer: slideFooterValueSchema.parse({
        text: "Confidential",
        size: "quarter",
        style: {
          position: "absolute",
          left: 48,
          top: 660,
          width: 320,
          height: 28,
          fontSize: 12,
        },
      }),
      slideNumber: slideNumberValueSchema.parse({
        size: "quarter",
        style: { position: "absolute", left: 1120, top: 660, width: 100 },
      }),
    });
    assert.equal(slideProps.id, "cover");
    assert.deepEqual(slideProps.style?.background, bg);

    const placeholderSpec: LayoutPlaceholderSpec =
      layoutPlaceholderSpecSchema.parse({
        type: "body",
        idx: 1,
        size: "half",
        style: {
          position: "absolute",
          left: 80,
          top: 140,
          width: 520,
          height: 400,
          background: "none",
          border: "none",
          boxShadow: "none",
          flipH: false,
          flipV: true,
        },
      });
    assert.equal(placeholderSpec.size, "half");
    assert.equal(placeholderSpec.style?.flipV, true);

    const sectionProps: SectionProps = sectionPropsSchema.parse({
      name: "Introduction",
    });
    assert.equal(sectionProps.name, "Introduction");

    assert.equal(deckPropsSchema.safeParse({ extra: true }).success, false);
    assert.equal(deckPropsSchema.safeParse({ width: 10 }).success, false);
    assert.equal(sectionPropsSchema.safeParse({ name: "  " }).success, false);
    assert.equal(slidePropsSchema.safeParse({ id: "" }).success, false);
    assert.equal(
      slidePropsSchema.safeParse({ id: "s1", style: { zIndex: 1 } }).success,
      false,
    );
  });

  it("preserves resolve BuildError codes and paths for Deck, Section, Slide, and LinkTarget", async () => {
    const resolve = createResolver([]);

    const expectBuildError = (
      fn: () => Promise<unknown>,
      expectedCode: string,
      expectedPath: string,
    ) =>
      assert.rejects(fn, (error: unknown) => {
        assert(error instanceof BuildError);
        assert.equal(
          error.diagnostics[0]?.code,
          expectedCode,
          `Expected ${expectedCode}, got ${error.diagnostics[0]?.code}: ${error.diagnostics[0]?.message}`,
        );
        assert.equal(error.diagnostics[0]?.path, expectedPath);
        return true;
      });

    const badDeckUnknown = createDeckNode({ unexpected: true } as never).append(
      createSlideNode({ id: "s1" }),
    );
    await expectBuildError(
      () => resolve(badDeckUnknown),
      "unknown-prop",
      "deck",
    );

    const badDeckDim = createDeckNode({ width: 10 }).append(
      createSlideNode({ id: "s1" }),
    );
    await expectBuildError(() => resolve(badDeckDim), "invalid-prop", "deck");

    const badDeckTitle = createDeckNode({ title: "bad\u0000title" }).append(
      createSlideNode({ id: "s1" }),
    );
    await expectBuildError(() => resolve(badDeckTitle), "invalid-prop", "deck");

    const badSectionProp = createDeckNode({}).append(
      createSectionNode({ name: "S1", extra: 1 } as never).append(
        createSlideNode({ id: "s1" }),
      ),
    );
    await expectBuildError(
      () => resolve(badSectionProp),
      "unknown-prop",
      "deck/section[1]",
    );

    const badSectionName = createDeckNode({}).append(
      createSectionNode({ name: "   " }).append(createSlideNode({ id: "s1" })),
    );
    await expectBuildError(
      () => resolve(badSectionName),
      "invalid-prop",
      "deck/section[1]",
    );

    const badSlideHidden = createDeckNode({}).append(
      createSlideNode({ id: "s1", hidden: "yes" as never }),
    );
    await expectBuildError(
      () => resolve(badSlideHidden),
      "invalid-prop",
      "deck/slide[s1]",
    );

    const badSlideStyle = createDeckNode({}).append(
      createSlideNode({ id: "s1", style: { zIndex: 2 } as never }),
    );
    await expectBuildError(
      () => resolve(badSlideStyle),
      "invalid-style",
      "deck/slide[s1]",
    );
  });

  it("preserves unit declarations, omitted vs explicit overrides, patch undefined removal, snapshotting, and identity", () => {
    // 1. "32pt" vs 32 vs "32px" preserved verbatim in CommonNode props
    const sPt = createSlideNode({ id: "s-pt", style: { fontSize: "32pt" } });
    const sNum = createSlideNode({ id: "s-num", style: { fontSize: 32 } });
    const sPx = createSlideNode({ id: "s-px", style: { fontSize: "32px" } });
    assert.equal(
      (sPt.props["style"] as { fontSize?: unknown }).fontSize,
      "32pt",
    );
    assert.equal((sNum.props["style"] as { fontSize?: unknown }).fontSize, 32);
    assert.equal(
      (sPx.props["style"] as { fontSize?: unknown }).fontSize,
      "32px",
    );

    // 2. Omitted default vs explicit equal-value override
    const omittedWidthDeck = createDeckNode({});
    const explicitWidthDeck = createDeckNode({ width: 1280 });
    assert.equal(Object.hasOwn(omittedWidthDeck.props, "width"), false);
    assert.equal(Object.hasOwn(explicitWidthDeck.props, "width"), true);
    assert.equal(explicitWidthDeck.props["width"], 1280);

    // 3. .style(patch) omission vs explicit undefined
    sPt.style({ color: "#AA0000" });
    assert.deepEqual(
      { ...(sPt.props["style"] as object) },
      {
        fontSize: "32pt",
        color: "#AA0000",
      },
    );
    sPt.style({ fontSize: undefined });
    assert.deepEqual(
      { ...(sPt.props["style"] as object) },
      {
        color: "#AA0000",
      },
    );
    assert.equal(
      Object.hasOwn(sPt.props["style"] as Record<string, unknown>, "fontSize"),
      false,
    );

    // 4. Call-time value snapshotting & instance identity preservation
    const morphScope = createMorphScope();
    const morphKey = morphScope.handle("hero");
    const handle = Object.assign(() => {}, { type: "motion-scope-handle" });
    const child = new CommonNode("box", "box", { id: "child" });
    const mutableStyle = { color: "#111111" };
    const mutableBytes = new Uint8Array([1, 2, 3, 4]);
    const node = new CommonNode("text", "text", {
      morphKey,
      background: { image: mutableBytes },
      motionHandle: handle,
      targetNode: child,
      style: mutableStyle,
    });
    mutableStyle.color = "#999999";
    mutableBytes[0] = 99;

    assert.equal((node.props["style"] as { color?: string }).color, "#111111");
    assert.equal(node.props["morphKey"], morphKey);
    assert.equal(node.props["motionHandle"], handle);
    assert.equal(node.props["targetNode"], child);
    assert(
      (node.props["background"] as { image?: unknown }).image instanceof
        Uint8Array,
    );
    assert.deepEqual(
      (node.props["background"] as { image: Uint8Array }).image,
      new Uint8Array([1, 2, 3, 4]),
    );
  });
});

describe("Container capability slots", () => {
  it("uses the selected background owner consistently on a master, layout, and slide", async () => {
    for (const owner of ["master", "layout", "slide"] as const) {
      for (const background of [
        { background: "#243658" },
        { style: { background: "#243658" } },
      ] as const) {
        const master = slideMaster(owner === "master" ? background : {});
        master.append(
          slideLayout({
            id: "layout",
            ...(owner === "layout" ? background : {}),
          }),
        );
        const document = deck().append(
          master,
          slide({ id: "page", ...(owner === "slide" ? background : {}) }),
        );
        const field =
          "background" in background ? "background" : "style.background";
        await assert.rejects(
          async () => createResolver([mastersCapability])(document),
          (error) => {
            assert(error instanceof BuildError);
            const diagnostic = error.diagnostics[0];
            assert.equal(diagnostic?.code, "missing-capability");
            assert.equal(diagnostic.capability, "slide-background");
            assert.equal(diagnostic.field, field);
            return true;
          },
        );
        const rendered = await emit(
          await createResolver([mastersCapability, slideBackgroundCapability])(
            document,
          ),
        );
        const output = unzipSync(rendered.pptx);
        const part = {
          master: "ppt/slideMasters/slideMaster1.xml",
          layout: "ppt/slideLayouts/slideLayout1.xml",
          slide: "ppt/slides/slide1.xml",
        }[owner];
        assert.match(
          strFromU8(output[part]!),
          /<p:bg>.*<a:srgbClr val="243658"/su,
        );
      }
    }
  });

  it("reports the capability declaration separately from the missing container field", async () => {
    for (const [props, field, capability] of [
      [{ advanceAfter: 1000 }, "advanceAfter", "transition"],
      [{ footer: "Confidential" }, "footer", "footer-placeholder"],
    ] as const) {
      await assert.rejects(
        createResolver([])(deck().append(slide({ id: "page", ...props }))),
        (error) => {
          assert(error instanceof BuildError);
          const diagnostic = error.diagnostics[0];
          assert.equal(diagnostic?.code, "missing-capability");
          assert.equal(diagnostic.capability, capability);
          assert.equal(diagnostic.field, field);
          return true;
        },
      );
    }
  });

  it("accepts a custom Deck property only when registered for Deck", async () => {
    const module: SlideCapabilityModule = {
      declaration: "fixture-deck-owner",
      containerSlots: { deck: ["fixtureLabel"] },
      slot: "background",
      codegen: defineSlideCodegen({
        slideProps: {
          fixtureLabel: (value, ctx) => expr(ctx.emitValueExpr(value)),
        },
      }),
      bindSlide() {
        throw new Error("The deck property does not bind to individual slides");
      },
    };
    const document = createDeckNode({ fixtureLabel: "registered" }).append(
      slide({ id: "page" }),
    );
    assert.equal((await createResolver([module])(document)).slides.length, 1);
    const generated = createCodegen([module])(document, { target: "vanilla" });
    assert.match(
      String(generated.files[generated.entry]),
      /fixtureLabel: "registered"/u,
    );
    await assert.rejects(
      async () =>
        createResolver([
          { ...module, containerSlots: { slide: ["fixtureLabel"] } },
        ])(document),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
    await assert.rejects(
      async () =>
        createResolver([mastersCapability, slideBackgroundCapability])(
          deck().append(
            slideMaster({ footer: true } as never).append(slideLayout()),
            slide({ id: "page" }),
          ),
        ),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
  });

  it("propagates dotted container slots across SlideMaster, SlideLayout, and Slide while stripping them from core style schemas", async () => {
    const observed: Array<{ readonly type: string; readonly tag: unknown }> =
      [];
    const dottedModule: SlideCapabilityModule = {
      declaration: "fixture-dotted-style",
      containerSlots: {
        master: ["style.fixtureTag"],
        layout: ["style.fixtureTag"],
        slide: ["style.fixtureTag"],
      },
      slot: "shape-tree",
      bindSlide(input) {
        const style = input.props["style"] as
          | Readonly<Record<string, unknown>>
          | undefined;
        observed.push({ type: input.type, tag: style?.["fixtureTag"] });
        return {
          resolveSlide: () => ({
            extensions: [],
            observation: { tag: style?.["fixtureTag"] },
            emit: () => ({ xml: "" }),
          }),
        };
      },
    };

    const masterNode = slideMaster({
      id: "m1",
      style: { fontSize: 20, fixtureTag: "master-tag" } as never,
    }).append(
      slideLayout({
        id: "l1",
        style: { fontSize: 18, fixtureTag: "layout-tag" } as never,
      }),
    );
    const doc = deck().append(
      masterNode,
      slide({
        id: "s1",
        style: { width: 100, fixtureTag: "slide-tag" } as never,
      }),
    );

    const resolution = await createResolver([mastersCapability, dottedModule])(
      doc,
    );
    assert.equal(resolution.slides.length, 1);
    assert.deepEqual(observed, [
      { type: "slide-master", tag: "master-tag" },
      { type: "slide-layout", tag: "layout-tag" },
      { type: "slide", tag: "slide-tag" },
    ]);

    await assert.rejects(
      async () => createResolver([mastersCapability])(doc),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "unknown-prop" &&
        error.diagnostics[0]?.field === "style.fixtureTag" &&
        error.diagnostics[0]?.path === "deck/slide-master[m1]",
    );
  });
});
