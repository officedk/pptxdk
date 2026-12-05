import assert from "node:assert/strict";

import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { footerPlaceholderCapability } from "#/capabilities/footer-placeholder/footer-placeholder.ts";
import { motionCapability } from "#/capabilities/motion/motion.ts";
import { notesCapability } from "#/capabilities/notes/notes.ts";
import { shapeCapability } from "#/capabilities/shape/shape.ts";
import { validateMediaPlacement } from "#/capabilities/shared/media-placement.ts";
import {
  createMotionScopeHandle,
  fade,
} from "#/capabilities/shared/motion-api.ts";
import { videoCapability } from "#/capabilities/video/entry.ts";
import {
  box,
  deck,
  motionScope,
  notes,
  shape,
  slide,
  step,
  video,
} from "#/document/document.ts";
import { createImporter, createResolver } from "#/document/stages.ts";
import {
  emit,
  assertXml10Characters,
  emittedBuildQuery,
  layoutXml,
  masterXml,
  pxToEmu,
  resolvedColorXml,
  themeOverrideXml,
  themeXml,
  validateOptions,
  xmlDocument,
  xmlEscape,
} from "#/emit/index.ts";
import { targets } from "#/kernel/build.ts";
import type {
  ObjectCapabilityModule,
  SlideCapabilityModule,
} from "#/kernel/capability.ts";
import type { CommonContainer } from "#/kernel/document.ts";
import {
  CommonNode,
  createDeckNode,
  createSectionNode,
  createSlideNode,
} from "#/kernel/document.ts";
import { BuildError, defineTheme, isTheme } from "#/kernel/index.ts";
import { createThemeContext } from "#/kernel/theme.ts";

const testMediaTimingCapability: ObjectCapabilityModule = {
  declaration: "video",
  validatePlacement: validateMediaPlacement,
  *bind(input, context) {
    const bound = yield* shapeCapability.bind(input, context);
    return {
      ...bound,
      resolve(resolveContext) {
        const object = bound.resolve(resolveContext);
        return {
          ...object,
          emit(emitContext) {
            const output = object.emit(emitContext);
            return {
              ...output,
              timing: (ids) => {
                const media = `<p:video><p:cMediaNode><p:cTn id="${ids.take()}"/><p:tgtEl><p:spTgt spid="${emitContext.id}"/></p:tgtEl></p:cMediaNode></p:video>`;
                const effectId = ids.take();
                const commandId = ids.take();
                const startupEffect = `<p:par><p:cTn id="${effectId}" nodeType="withEffect" presetClass="mediacall" presetID="1"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="${commandId}" dur="1"/><p:tgtEl><p:spTgt spid="${emitContext.id}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>`;
                return {
                  rootChildren: [media],
                  startupEffects: [startupEffect],
                };
              },
            };
          },
        };
      },
    };
  },
};

describe("Shared slide timing", () => {
  it("writes one timing root with unique IDs with or without the motion capability", async () => {
    for (const includeMotion of [false, true]) {
      const video = new CommonNode("video", "video", {
        name: "Video",
        style: { width: 80, height: 45 },
      });
      const page = createSlideNode({ id: "timing" }).append(video);
      if (includeMotion)
        page.append(shape({ enter: fade(), style: { width: 50, height: 30 } }));

      const document = createDeckNode({ width: 640, height: 360 }).append(page);
      const resolve = createResolver(
        includeMotion
          ? [testMediaTimingCapability, shapeCapability, motionCapability]
          : [testMediaTimingCapability],
      );
      const { pptx } = await emit(await resolve(document));
      const xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      assert.equal([...xml.matchAll(/<p:timing>/gu)].length, 1);
      assert.equal([...xml.matchAll(/nodeType="tmRoot"/gu)].length, 1);
      assert.equal([...xml.matchAll(/nodeType="mainSeq"/gu)].length, 1);
      const sequence =
        /<p:cTn id="(\d+)" dur="indefinite" nodeType="mainSeq">/u.exec(xml);
      assert.ok(sequence);
      const mainSequenceId = sequence[1];
      assert.ok(
        xml.includes(
          `<p:cond evt="onBegin" delay="0"><p:tn val="${mainSequenceId}"/></p:cond>`,
        ),
      );
      assert.ok(
        xml.indexOf('presetClass="mediacall"') < xml.indexOf("<p:video>"),
      );
      assert.match(xml, /<p:video>.*?<p:spTgt spid="2"\/>.*?<\/p:video>/u);
      const ids = [...xml.matchAll(/<p:cTn id="(\d+)"/gu)].map((match) =>
        Number(match[1]),
      );
      assert.equal(new Set(ids).size, ids.length);
      assert.equal(ids[0], 1);
    }
  });

  it("rejects media wrapped in a Step, MotionScope, or animated canvas container", async () => {
    const resolve = createResolver([testMediaTimingCapability]);
    for (const container of [
      step(),
      motionScope(createMotionScopeHandle()),
      box({ enter: fade() }),
    ]) {
      const video = new CommonNode("video", "video");
      const document = createDeckNode({ width: 640, height: 360 }).append(
        createSlideNode({ id: "timing" }).append(
          (container as CommonContainer).append(video),
        ),
      );
      await assert.rejects(
        resolve(document),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            (entry) =>
              entry.code === "invalid-structure" &&
              entry.path.endsWith("/video[1]"),
          ),
      );
    }
  });
});

describe("Emit pure unit contract", () => {
  it("converts pixels to EMUs, escapes XML 1.0 strings, and formats color and document XML", () => {
    assert.equal(pxToEmu(1), 9525);
    assert.equal(pxToEmu(96), 914400);

    assert.equal(
      xmlEscape(`A & B <tag> "q" 's'\t\r\n`),
      "A &amp; B &lt;tag&gt; &quot;q&quot; &apos;s&apos;&#x9;&#xD;&#xA;",
    );
    assertXml10Characters("Valid text \t\n\r 中文");
    assert.throws(
      () => assertXml10Characters("bad\u0001char"),
      /not allowed in XML 1\.0/u,
    );
    assert.throws(() => xmlEscape("bad\u000bchar"), /not allowed in XML 1\.0/u);

    assert.equal(
      resolvedColorXml({ hex: "112233" }),
      '<a:srgbClr val="112233"/>',
    );
    assert.equal(
      resolvedColorXml({
        hex: "112233",
        slot: "accent1",
        lumMod: 0.6,
        lumOff: 0.4,
        alpha: 0.5,
      }),
      '<a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/><a:alpha val="50000"/></a:schemeClr>',
    );
    assert.equal(
      xmlDocument("<p:sld/>"),
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld/>',
    );
  });

  it("validates emit options and rejects invalid target or option shapes with BuildError", () => {
    assert.deepEqual(validateOptions({}), targets.transitional);
    assert.deepEqual(
      validateOptions({ embedFonts: "subset" }),
      targets.transitional,
    );

    for (const badOptions of [
      { embedFonts: "none" },
      { target: { format: "strict" } },
      { target: { format: "transitional", extensions: ["unknown-ext"] } },
      { unknownField: true },
    ]) {
      assert.throws(
        () => validateOptions(badOptions as never),
        (error: unknown) =>
          error instanceof BuildError && error.diagnostics.length > 0,
      );
    }
  });

  it("emits a valid PPTX ZIP archive for a resolved deck and rejects aborted or forbidden-extension builds", async () => {
    const resolve = createResolver([]);
    const doc = createDeckNode({ width: 960, height: 540 }).append(
      createSlideNode({ id: "intro" }),
    );
    const resolution = await resolve(doc);
    const emitted = await emit(resolution);

    assert.ok(emitted.pptx instanceof Uint8Array);
    assert.ok(emitted.pptx.byteLength > 0);
    assert.equal(
      Buffer.from(emitted.pptx).readUInt32LE(0),
      0x04034b50,
      "Expected PKZIP signature",
    );
    assert.equal(emitted.report.slides.length, 1);
    assert.equal(emitted.report.slides[0]?.id, "intro");

    const query = emittedBuildQuery(emitted.report, resolution);
    assert.equal(query.slides.length, 1);
    assert.equal(query.slide("intro").id, "intro");

    const controller = new AbortController();
    const reason = new Error("aborted emit");
    controller.abort(reason);
    await assert.rejects(
      async () => emit(resolution, { signal: controller.signal }),
      (error: unknown) => error === reason,
    );

    const sectionCapability: SlideCapabilityModule = {
      declaration: "test-sections",
      slot: "timing",
      bindSections: () => ({
        extensions: ["p14"],
        emit: () => ({ xml: "" }),
      }),
      bindSlide: () => ({
        resolveSlide: () => ({
          extensions: [],
          emit: () => ({ xml: "" }),
        }),
      }),
    };
    const resolveWithSections = createResolver([sectionCapability]);
    const sectioned = createDeckNode({ width: 960, height: 540 }).append(
      createSectionNode({ name: "Sec" }).append(createSlideNode({ id: "s1" })),
    );
    const sectionedResolution = await resolveWithSections(sectioned);
    await assert.rejects(
      async () => emit(sectionedResolution, { target: targets.baselineOnly }),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "target-violation",
    );

    assert.ok(CommonNode);
  });

  it("emits OS/2 panose and pitchFamily attributes on theme font slots when Font faces carry SFNT bytes", () => {
    // Build a minimal valid SFNT containing OS/2 (panose=02 0B 06 03 02 02 02 02 02 04 -> Swiss/Sans proportional = 0x22 = 34) and post.
    const os2 = new Uint8Array(78);
    const panose = [2, 11, 6, 3, 2, 2, 2, 2, 2, 4];
    os2.set(panose, 32);
    const post = new Uint8Array(32);

    const sfnt = new Uint8Array(12 + 2 * 16 + 80 + 32);
    const view = new DataView(sfnt.buffer);
    view.setUint32(0, 0x00010000);
    view.setUint16(4, 2);
    sfnt.set([0x4f, 0x53, 0x2f, 0x32], 12); // "OS/2"
    view.setUint32(20, 44);
    view.setUint32(24, 78);
    sfnt.set([0x70, 0x6f, 0x73, 0x74], 28); // "post"
    view.setUint32(36, 44 + 80);
    view.setUint32(40, 32);
    sfnt.set(os2, 44);
    sfnt.set(post, 44 + 80);

    const theme = defineTheme({
      name: "Classified Theme",
      fonts: {
        major: {
          family: "Custom Sans",
          faces: [{ weight: 400, style: "normal", data: sfnt }],
          substitute: true,
        },
        minor: "Plain System Font",
      },
    });
    assert.equal(isTheme(theme), true);
    const xml = themeXml(theme);
    assert.match(
      xml,
      /<a:majorFont><a:latin typeface="Custom Sans" panose="020B0603020202020204" pitchFamily="34"\/><a:ea typeface="Custom Sans" panose="020B0603020202020204" pitchFamily="34"\/><a:cs typeface="Custom Sans"\/><\/a:majorFont>/u,
    );
    assert.match(
      xml,
      /<a:minorFont><a:latin typeface="Plain System Font"\/><a:ea typeface="Plain System Font"\/><a:cs typeface="Plain System Font"\/><\/a:minorFont>/u,
    );
  });

  it("emits orthogonal majorEastAsian and minorEastAsian slots on themeXml and themeOverrideXml", () => {
    const base = defineTheme({
      name: "Bilingual",
      fonts: {
        major: "Inter",
        minor: "Aptos",
        majorEastAsian: "PingFang SC",
        minorEastAsian: "Noto Sans SC",
      },
    });
    const xml = themeXml(base);
    assert.match(
      xml,
      /<a:majorFont><a:latin typeface="Inter"\/><a:ea typeface="PingFang SC"\/><a:cs typeface="Inter"\/><\/a:majorFont>/u,
    );
    assert.match(
      xml,
      /<a:minorFont><a:latin typeface="Aptos"\/><a:ea typeface="Noto Sans SC"\/><a:cs typeface="Aptos"\/><\/a:minorFont>/u,
    );

    const ovrXml = themeOverrideXml(
      { fonts: { minorEastAsian: "Microsoft YaHei" } },
      base,
    );
    assert.match(
      ovrXml,
      /<a:minorFont><a:latin typeface="Aptos"\/><a:ea typeface="Microsoft YaHei"\/><a:cs typeface="Aptos"\/><\/a:minorFont>/u,
    );
  });

  it("pads theme formatScheme style lists to at least 3 items in themeXml", () => {
    const theme = defineTheme({
      name: "PartialFmt",
      formatScheme: {
        fillStyles: [{ kind: "solid", color: { color: "phClr" } }],
        lineStyles: [{ widthEmu: 9525 }],
        effectStyles: [{}],
        bgFillStyles: [{ kind: "solid", color: { color: "phClr" } }],
      },
    });
    const xml = themeXml(theme);
    const fillMatch = /<a:fillStyleLst>([\s\S]*?)<\/a:fillStyleLst>/u.exec(xml);
    const lnMatch = /<a:lnStyleLst>([\s\S]*?)<\/a:lnStyleLst>/u.exec(xml);
    const effMatch = /<a:effectStyleLst>([\s\S]*?)<\/a:effectStyleLst>/u.exec(
      xml,
    );
    const bgMatch = /<a:bgFillStyleLst>([\s\S]*?)<\/a:bgFillStyleLst>/u.exec(
      xml,
    );
    assert.ok(fillMatch && lnMatch && effMatch && bgMatch);
    assert.equal(fillMatch[1]!.match(/<a:solidFill>/gu)?.length, 3);
    assert.equal(lnMatch[1]!.match(/<a:ln\b/gu)?.length, 3);
    assert.equal(effMatch[1]!.match(/<a:effectStyle>/gu)?.length, 3);
    assert.equal(bgMatch[1]!.match(/<a:solidFill>/gu)?.length, 3);
  });

  it("materializes the East Asian slot beside the Latin face in master <a:defRPr> without leaking fontFamily into <a:ea>", () => {
    const theme = defineTheme({
      name: "DualScript",
      fonts: {
        major: "Inter",
        minor: "Aptos",
        majorEastAsian: "PingFang SC",
        minorEastAsian: "Noto Sans SC",
      },
    });
    const themeContext = createThemeContext(theme);
    const mXml = masterXml(
      {
        key: "master-1",
        theme,
        layouts: [],
        textStyles: {
          titleStyle: {
            1: { fontFamily: "Arial" },
          },
          bodyStyle: {
            1: { eastAsianFontFamily: "Microsoft YaHei" },
          },
        },
      },
      [{ id: 2147483649, rId: "rId1" }],
      themeContext,
    );
    assert.match(
      mXml,
      /<p:titleStyle><a:lvl1pPr><a:defRPr><a:latin typeface="Arial"\/><a:ea typeface="\+mn-ea"\/><a:cs typeface="Arial"\/><\/a:defRPr><\/a:lvl1pPr><\/p:titleStyle>/u,
    );
    assert.doesNotMatch(mXml, /<a:ea typeface="Arial"\/>/u);
    assert.match(
      mXml,
      /<p:bodyStyle><a:lvl1pPr><a:defRPr><a:ea typeface="Microsoft YaHei"\/><\/a:defRPr><\/a:lvl1pPr><\/p:bodyStyle>/u,
    );

    const lXml = layoutXml(
      {
        key: "layout-1",
        name: "DualScriptLayout",
        type: "obj",
        placeholders: {
          title: {
            type: "title",
            style: { fontFamily: "Georgia" },
          },
          body: {
            type: "body",
            idx: 1,
            listStyles: {
              1: { fontFamily: "Helvetica" },
              2: { eastAsianFontFamily: "SimSun" },
            },
          },
        },
      },
      themeContext,
    );
    // Layout levels stay below the master text styles and keep inheriting their East Asian face.
    assert.match(
      lXml,
      /<a:latin typeface="Georgia"\/><a:cs typeface="Georgia"\/>/u,
    );
    assert.doesNotMatch(lXml, /<a:ea typeface="Georgia"\/>/u);
    assert.match(
      lXml,
      /<a:latin typeface="Helvetica"\/><a:cs typeface="Helvetica"\/>/u,
    );
    assert.doesNotMatch(lXml, /<a:ea typeface="Helvetica"\/>/u);
    assert.match(lXml, /<a:ea typeface="SimSun"\/>/u);
  });
});

it("writes independent print masters and copies enabled notes corners only onto notes pages", async () => {
  const document = deck({
    style: { lang: "fr-FR" },
    notesHeaderFooter: {
      header: "Notes header",
      dateTime: { format: "datetime3" },
      footer: false,
      pageNumber: true,
    },
    handoutHeaderFooter: { header: "Handout header", footer: "Handout footer" },
  });
  document.append(slide({ id: "annotated" }).append(notes("Cue")));
  document.append(slide({ id: "unannotated" }));

  const resolve = createResolver([
    footerPlaceholderCapability,
    notesCapability,
  ]);
  const entries = unzipSync((await emit(await resolve(document))).pptx);
  const xml = (path: string) => strFromU8(entries["ppt/" + path]!);
  assert.match(
    xml("presentation.xml"),
    /<\/p:sldMasterIdLst><p:notesMasterIdLst>.*?<\/p:notesMasterIdLst><p:handoutMasterIdLst>.*?<\/p:handoutMasterIdLst><p:sldIdLst>/u,
  );
  assert.match(
    xml("presentation.xml"),
    /<p:notesSz cx="7560000" cy="10692000"\/>/u,
  );
  assert.match(xml("notesMasters/notesMaster1.xml"), /Notes header/u);
  assert.match(xml("handoutMasters/handoutMaster1.xml"), /Handout footer/u);
  const page = xml("notesSlides/notesSlide1.xml");
  assert.match(page, /Notes header/u);
  assert.match(page, /type="datetime3"><a:rPr lang="fr-FR"\/>/u);
  assert.match(page, /type="sldNum" sz="quarter" idx="5"/u);
  assert.doesNotMatch(page, /type="ftr"/u);
  assert.equal(entries["ppt/notesSlides/notesSlide2.xml"], undefined);

  const noNotes = deck({ notesHeaderFooter: { header: "Standalone" } }).append(
    slide({ id: "notes-slide" }),
  );
  const standalone = unzipSync(
    (await emit(await createResolver([footerPlaceholderCapability])(noNotes)))
      .pptx,
  );
  assert.match(
    strFromU8(standalone["ppt/notesMasters/notesMaster1.xml"]!),
    /Standalone/u,
  );
  assert.equal(standalone["ppt/notesSlides/notesSlide1.xml"], undefined);
  await assert.rejects(
    async () => createResolver([])(noNotes),
    (error: unknown) =>
      error instanceof BuildError &&
      error.diagnostics[0]?.code === "missing-capability",
  );
});

it("imports a standalone media click sequence without requiring the motion capability", async () => {
  const capabilities = [videoCapability];
  const document = deck({ width: 640, height: 360 }).append(
    slide({ id: "page" }).append(
      video({
        id: "clip",
        src: { externalUrl: "https://example.com/clip.mp4" },
        loop: true,
      }),
    ),
  );
  const { pptx } = await emit(await createResolver(capabilities)(document));
  const imported = await createImporter(capabilities)(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const resolved = await createResolver(capabilities)(imported.document);
  assert.equal(resolved.report.slides[0]?.objects[0]?.video?.autoPlay, false);
  assert.equal(resolved.report.slides[0]?.objects[0]?.video?.loop, true);
});

it("keeps print master metadata when dropping custom decorations and conflicting page text", async () => {
  const document = deck({
    notesHeaderFooter: {
      header: "Master text",
      dateTime: { format: "datetime3", lang: "fr-FR" },
    },
    handoutHeaderFooter: {
      header: true,
      footer: "",
      dateTime: "Edition",
      pageNumber: false,
    },
  }).append(slide({ id: "notes-slide" }).append(notes("Cue")));
  const capabilities = [footerPlaceholderCapability, notesCapability];
  const entries = unzipSync(
    (await emit(await createResolver(capabilities)(document))).pptx,
  );
  const notesPage = "ppt/notesSlides/notesSlide1.xml";
  entries[notesPage] = strToU8(
    strFromU8(entries[notesPage]!).replace("Master text", "Page-only text"),
  );
  const notesMaster = "ppt/notesMasters/notesMaster1.xml";
  entries[notesMaster] = strToU8(
    strFromU8(entries[notesMaster]!).replace(
      '<p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef>',
      '<p:bgPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:effectLst/></p:bgPr>',
    ),
  );
  const handout = "ppt/handoutMasters/handoutMaster1.xml";
  entries[handout] = strToU8(
    strFromU8(entries[handout]!).replace(
      "</p:spTree>",
      '<p:sp><p:nvSpPr><p:cNvPr id="99" name="Print decoration"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree>',
    ),
  );
  const bytes = zipSync(entries);
  const imported = await createImporter(capabilities)(bytes);
  assert.deepEqual(
    structuredClone(imported.document.props["notesHeaderFooter"]),
    {
      header: "Master text",
      dateTime: { format: "datetime3", lang: "fr-FR" },
    },
  );
  assert.deepEqual(
    structuredClone(imported.document.props["handoutHeaderFooter"]),
    {
      header: true,
      footer: "",
      dateTime: "Edition",
      pageNumber: false,
    },
  );
  const printDiagnostics = imported.report.diagnostics.filter(({ location }) =>
    [notesMaster, handout, notesPage].includes(location.part),
  );
  assert.equal(printDiagnostics.length, 3);
  assert.ok(
    printDiagnostics.some(
      ({ code, location }) =>
        code === "compatibility-fallback" && location.part === notesPage,
    ),
  );
  for (const part of [notesMaster, handout]) {
    assert.ok(
      printDiagnostics.some(
        (entry) =>
          entry.code === "unsupported-mechanism" &&
          entry.location.part === part &&
          entry.loss?.lost === "custom-print-layout",
      ),
    );
  }
  const trimmed = await createImporter([notesCapability])(bytes);
  for (const part of [notesMaster, handout]) {
    assert.ok(
      trimmed.report.diagnostics.some(
        (entry) =>
          entry.code === "unsupported-mechanism" &&
          entry.mechanismHint === "print-header-footer" &&
          entry.location.part === part,
      ),
    );
  }
});
