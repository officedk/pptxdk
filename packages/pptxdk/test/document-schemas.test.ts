import assert from "node:assert/strict";

import {
  BuildError,
  CommonNode,
  createMorphScope,
  deckPropsSchema,
  resourceSourceSchema,
  resolve,
  sectionPropsSchema,
  slideBackgroundSchema,
  slideFooterValueSchema,
  slideLayoutDataPropsSchema,
  slideMasterDataPropsSchema,
  slideNumberValueSchema,
  slidePropsSchema,
  type CapabilityModule,
  type DeckProps,
  type SectionProps,
  type SlideBackground,
} from "@officedk/pptxdk";
import {
  createResolver,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import {
  dateTime,
  deck,
  paragraph,
  section,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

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
      deckPropsSchema.safeParse({
        notesHeaderFooter: { dateTime: { lang: "bad lang!" } },
      }).success,
      false,
    );

    const slideProps = slidePropsSchema.parse({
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

    const layout = slideLayoutDataPropsSchema.parse({
      id: "layout",
      name: "Layout",
      type: "blank",
      placeholders: {
        body: {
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
        },
      },
    });
    assert.equal(layout.placeholders?.body?.size, "half");
    // Desktop PowerPoint rejects `hdr` on slide layouts and accepts only the 6 master
    // placeholder roles (`title`, `body`, `dt`, `sldNum`, `ftr`, `hdr`) on slide masters.
    assert.equal(
      slideLayoutDataPropsSchema.safeParse({
        placeholders: { p: { type: "hdr" } },
      }).success,
      false,
    );
    for (const role of ["title", "body", "dt", "sldNum", "ftr", "hdr"]) {
      assert.equal(
        slideMasterDataPropsSchema.safeParse({
          placeholders: { p: { type: role } },
        }).success,
        true,
        `slideMasterDataPropsSchema must accept ${role}`,
      );
    }
    for (const role of [
      "obj",
      "ctrTitle",
      "subTitle",
      "content",
      "pic",
      "chart",
      "tbl",
      "clipArt",
      "dgm",
      "media",
    ]) {
      assert.equal(
        slideMasterDataPropsSchema.safeParse({
          placeholders: { p: { type: role } },
        }).success,
        false,
        `slideMasterDataPropsSchema must reject ${role}`,
      );
    }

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
    const resolveEmpty = createResolver([]);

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

    const badDeckUnknown = deck({ unexpected: true } as never).append(
      slide({ id: "s1" }),
    );
    await expectBuildError(
      () => resolveEmpty(badDeckUnknown),
      "unknown-prop",
      "deck",
    );

    const badDeckDim = deck({ width: 10 }).append(slide({ id: "s1" }));
    await expectBuildError(
      () => resolveEmpty(badDeckDim),
      "invalid-prop",
      "deck",
    );

    const badDeckTitle = deck({ title: "bad\u0000title" }).append(
      slide({ id: "s1" }),
    );
    await expectBuildError(
      () => resolveEmpty(badDeckTitle),
      "invalid-prop",
      "deck",
    );

    const badSectionProp = deck({}).append(
      section({ name: "S1", extra: 1 } as never).append(slide({ id: "s1" })),
    );
    await expectBuildError(
      () => resolveEmpty(badSectionProp),
      "unknown-prop",
      "deck/section[1]",
    );

    const badSectionName = deck({}).append(
      section({ name: "   " }).append(slide({ id: "s1" })),
    );
    await expectBuildError(
      () => resolveEmpty(badSectionName),
      "invalid-prop",
      "deck/section[1]",
    );

    const badSlideHidden = deck({}).append(
      slide({ id: "s1", hidden: "yes" as never }),
    );
    await expectBuildError(
      () => resolveEmpty(badSlideHidden),
      "invalid-prop",
      "deck/slide[s1]",
    );

    const badSlideStyle = deck({}).append(
      slide({ id: "s1", style: { zIndex: 2 } as never }),
    );
    await expectBuildError(
      () => resolveEmpty(badSlideStyle),
      "invalid-style",
      "deck/slide[s1]",
    );

    const badDateTime = deck({}).append(
      slide({ id: "s1" }).append(
        text(
          [paragraph([dateTime({ id: "dt", format: "bad-format" as never })])],
          { id: "t1", style: { width: 100, height: 40 } },
        ),
      ),
    );
    await assert.rejects(resolve(badDateTime), (error: unknown) => {
      assert(error instanceof BuildError);
      assert.equal(
        error.diagnostics[0]?.path,
        "deck/slide[s1]/text[t1]/paragraph[1]/date-time[dt]",
      );
      return true;
    });
  });

  it("preserves unit declarations, omitted vs explicit overrides, patch undefined removal, snapshotting, and identity", () => {
    const sPt = slide({ id: "s-pt", style: { fontSize: "32pt" } });
    const sNum = slide({ id: "s-num", style: { fontSize: 32 } });
    const sPx = slide({ id: "s-px", style: { fontSize: "32px" } });
    assert.equal(
      (sPt.props["style"] as { fontSize?: unknown }).fontSize,
      "32pt",
    );
    assert.equal((sNum.props["style"] as { fontSize?: unknown }).fontSize, 32);
    assert.equal(
      (sPx.props["style"] as { fontSize?: unknown }).fontSize,
      "32px",
    );

    const omittedWidthDeck = deck({});
    const explicitWidthDeck = deck({ width: 1280 });
    assert.equal(Object.hasOwn(omittedWidthDeck.props, "width"), false);
    assert.equal(Object.hasOwn(explicitWidthDeck.props, "width"), true);
    assert.equal(explicitWidthDeck.props["width"], 1280);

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
      { color: "#AA0000" },
    );
    assert.equal(
      Object.hasOwn(sPt.props["style"] as Record<string, unknown>, "fontSize"),
      false,
    );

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
    const mastersOnly = createResolver(await selectCapabilities(["masters"]));
    const withBackground = createResolver(
      await selectCapabilities(["masters", "slide-background"]),
    );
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
        await assert.rejects(mastersOnly(document), (error) => {
          assert(error instanceof BuildError);
          const diagnostic = error.diagnostics[0];
          assert.equal(diagnostic?.code, "missing-capability");
          assert.equal(diagnostic.capability, "slide-background");
          assert.equal(diagnostic.field, field);
          return true;
        });
        await withBackground(document);
      }
    }
  });

  it("reports the capability declaration separately from the missing container field", async () => {
    const empty = createResolver([]);
    for (const [props, field, capability] of [
      [{ advanceAfter: 1000 }, "advanceAfter", "transition"],
      [{ footer: "Confidential" }, "footer", "footer-placeholder"],
    ] as const) {
      await assert.rejects(
        empty(deck().append(slide({ id: "page", ...props }))),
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
    type SlideModule = Extract<
      CapabilityModule,
      { readonly bindSlide: unknown }
    >;
    const module: SlideModule = {
      declaration: "fixture-deck-owner",
      containerSlots: { deck: ["fixtureLabel"] },
      slot: "background",
      bindSlide() {
        throw new Error("The deck property does not bind to individual slides");
      },
    };
    const document = deck({ fixtureLabel: "registered" } as never).append(
      slide({ id: "page" }),
    );
    assert.equal((await createResolver([module])(document)).slides.length, 1);
    await assert.rejects(
      async () =>
        createResolver([
          { ...module, containerSlots: { slide: ["fixtureLabel"] } },
        ])(document),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "unknown-prop",
    );
    const mastersWithBackground = createResolver(
      await selectCapabilities(["masters", "slide-background"]),
    );
    await assert.rejects(
      async () =>
        mastersWithBackground(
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
    type SlideModule = Extract<
      CapabilityModule,
      { readonly bindSlide: unknown }
    >;
    const observed: Array<{ readonly type: string; readonly tag: unknown }> =
      [];
    const dottedModule: SlideModule = {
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

    const withMasters = createResolver(await selectCapabilities(["masters"]));
    const resolution = await createResolver([
      ...(await selectCapabilities(["masters"])),
      dottedModule,
    ])(doc);
    assert.equal(resolution.slides.length, 1);
    assert.deepEqual(observed, [
      { type: "slide-master", tag: "master-tag" },
      { type: "slide-layout", tag: "layout-tag" },
      { type: "slide", tag: "slide-tag" },
    ]);

    await assert.rejects(
      async () => withMasters(doc),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "unknown-prop" &&
        error.diagnostics[0]?.field === "style.fixtureTag" &&
        error.diagnostics[0]?.path === "deck/slide-master[m1]",
    );
  });
});
