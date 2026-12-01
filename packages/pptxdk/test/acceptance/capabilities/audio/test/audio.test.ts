import assert from "node:assert/strict";

import { resolve } from "@officedk/pptxdk";
import type { CommonContainer } from "@officedk/pptxdk/vanilla";
import { audio, box, deck, slide } from "@officedk/pptxdk/vanilla";
import { it } from "vitest";

it("retains the default audio layout and effective hiding in the slide locator", async () => {
  const resolution = await resolve(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "page" }).append(
        box({ style: { width: 100, height: 100 } }).append(
          audio({
            id: "sound",
            autoPlay: true,
            src: { externalUrl: "https://example.com/tone.wav" },
          }),
        ),
      ),
    ),
  );
  const sound = resolution.slide("page").get("sound");
  assert.equal(sound.kind, "audio");
  assert.deepEqual(sound.box, { x: 0, y: 0, width: 40, height: 40 });
  assert.deepEqual(sound.audio, {
    kind: "external",
    url: "https://example.com/tone.wav",
    contentType: "audio/wav",
    autoPlay: true,
    loop: false,
    muted: false,
    volume: 1,
    hideDuringShow: true,
  });
});

it("omits hidden audio from the static preview and preserves visible external posters", async () => {
  const { preview } = await import("@officedk/pptxdk/preview");
  const src = { externalUrl: "https://example.com/tone.wav" };
  const hidden = audio({
    id: "hidden",
    src,
    autoPlay: true,
    poster: { externalUrl: "https://example.com/hidden.png" },
    style: { position: "absolute", left: 125, top: 65 },
  });
  const hiddenClick = audio({
    id: "hidden-click",
    src,
    hideDuringShow: true,
    style: { position: "absolute", left: 185, top: 65 },
  });
  const visible = () =>
    audio({
      id: "visible",
      src,
      autoPlay: true,
      hideDuringShow: false,
      poster: { externalUrl: "https://example.com/visible.png" },
    });
  const withHidden = await preview(
    deck().append(slide({ id: "page" }).append(visible(), hidden, hiddenClick)),
  );
  const visibleOnly = await preview(
    deck().append(slide({ id: "page" }).append(visible())),
  );
  assert.deepEqual(
    withHidden.pages[0]?.nodes.map(({ authorId }) => authorId),
    ["visible"],
  );
  assert.deepEqual(
    withHidden.pages[0]?.placeholders.map(({ url }) => url),
    ["https://example.com/visible.png"],
  );
  assert.equal(withHidden.pages[0]?.svg, visibleOnly.pages[0]?.svg);
  assert.deepEqual(withHidden.pages[0]?.png, visibleOnly.pages[0]?.png);
});

it("writes and reimports the authored trim range for a PCM WAV", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const header = Buffer.from(
    "5249464624f4010057415645666d74201000000001000100803e0000007d0000020010006461746100f40100",
    "hex",
  );
  const src = new Uint8Array(128044);
  src.set(header);
  const trim = { start: 250, end: 2800 };
  const { pptx } = await build(
    deck().append(slide({ id: "page" }).append(audio({ src, trim }))),
  );
  assert.match(
    strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!),
    /<p14:trim st="250" end="1200"\/>/u,
  );
  const imported = await importPptx(pptx);
  const result = await resolve(imported.document);
  assert.deepEqual(result.report.slides[0]?.objects[0]?.audio?.trim, trim);
  const entries = unzipSync(pptx);
  const part = "ppt/slides/slide1.xml";
  entries[part] = strToU8(
    strFromU8(entries[part]!).replace(
      'st="250" end="1200"',
      'st="250" end="-1"',
    ),
  );
  const recovered = await importPptx(zipSync(entries));
  assert.ok(
    recovered.report.diagnostics.some(
      (issue) =>
        issue.code === "invalid-xml-value" &&
        issue.disposition === "recovered" &&
        issue.attributeOrElement === "p14:trim",
    ),
  );
  const recoveredResult = await resolve(recovered.document);
  assert.deepEqual(recoveredResult.report.slides[0]?.objects[0]?.audio?.trim, {
    start: 250,
  });
});

it("reports typed build errors for unsupported audio files, placements, and properties", async () => {
  const { BuildError, build, fade, targets } = await import("@officedk/pptxdk");
  const { build: buildSelected } = await import("@officedk/pptxdk");
  const {
    createMotionScopeHandle,
    defineSlideLayout,
    group,
    motionScope,
    slideLayout,
    slideMaster,
    step,
  } = await import("@officedk/pptxdk/vanilla");
  const src = { externalUrl: "https://example.com/tone.wav" };
  const inSlide = (object = audio({ src })) =>
    deck().append(slide({ id: "page" }).append(object));
  const typed = (code: string) => (error: unknown) =>
    error instanceof BuildError &&
    error.diagnostics.some((issue) => issue.code === code);

  for (const source of [
    new Uint8Array(),
    Uint8Array.of(0xff, 0xff, 0xff, 0xff),
    new Uint8Array(Buffer.from("524946460000000041564920", "hex")),
    new Uint8Array(
      Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
    ),
  ]) {
    await assert.rejects(
      build(inSlide(audio({ src: source }))),
      typed("invalid-resource"),
    );
  }

  for (const host of [
    group({}),
    step({}),
    motionScope(createMotionScopeHandle()),
    box({ enter: fade() }),
  ]) {
    await assert.rejects(
      build(
        deck().append(
          slide({ id: "page" }).append(
            (host as CommonContainer).append(audio({ src })),
          ),
        ),
      ),
      typed("invalid-structure"),
    );
  }
  const layout = defineSlideLayout({
    id: "media-layout",
    name: "Media layout",
    placeholders: { media: { type: "media", idx: 1 } },
  });
  for (const owner of [
    // @ts-expect-error Exercise invalid placement supplied at runtime.
    slideMaster({ id: "master", name: "Master" }).append(audio({ src })),
    slideMaster({ id: "master", name: "Master" }).append(
      // @ts-expect-error Exercise invalid placement supplied at runtime.
      slideLayout(layout).append(audio({ src })),
    ),
  ]) {
    await assert.rejects(
      build(deck().append(owner, slide({ id: "page" }))),
      typed("invalid-structure"),
    );
  }
  const badFill = { media: audio({ src }) } as unknown as NonNullable<
    Parameters<typeof slide<typeof layout>>[0]["placeholders"]
  >;
  await assert.rejects(
    build(
      deck().append(
        slideMaster({ id: "master", name: "Master" }).append(
          slideLayout(layout),
        ),
        slide({ id: "page", layout, placeholders: badFill }),
      ),
    ),
    typed("unknown-prop"),
  );
  for (const unsupported of [
    { placeholder: "media" },
    { morphKey: "same" },
    { link: "https://example.com" },
  ]) {
    const props = { src, ...unsupported };
    await assert.rejects(
      build(inSlide(audio(props))),
      typed(
        "placeholder" in unsupported ? "invalid-structure" : "unknown-prop",
      ),
    );
  }
  const motion = { src, enter: fade() };
  await assert.rejects(
    build(inSlide(audio(motion))),
    typed("invalid-structure"),
  );
  const visual = { src, style: { width: 45, rotate: 90 } };
  await assert.rejects(build(inSlide(audio(visual))), typed("invalid-prop"));
  await assert.rejects(
    build(inSlide(), { target: targets.baselineOnly }),
    typed("target-violation"),
  );
  await assert.rejects(
    buildSelected(inSlide(), { capabilities: [] }),
    typed("missing-capability"),
  );
});

it("recognizes MPEG audio with and without an ID3v2 tag and audio-only ISO BMFF", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, unzipSync } = await import("fflate");
  // Two complete MPEG-2 Layer III frames at 16 kHz, with 576 samples each.
  const frames = Buffer.alloc(576);
  const frameHeader = Buffer.from("fff388c0", "hex");
  frames.set(frameHeader, 0);
  frames.set(frameHeader, 288);
  const tagged = Buffer.concat([
    Buffer.from("49443304000000000000", "hex"),
    frames,
  ]);
  // An ISO BMFF audio-only track may use a generic MP4 major brand.
  const m4a = Buffer.from(
    "000000146674797069736f6d000000006d703432" +
      "000000506d6f6f760000001c6d766864000000000000000000000000000003e800000fa0" +
      "0000002c7472616b000000246d6469610000001c68646c720000000000000000736f756e0000000000000000",
    "hex",
  );
  const { pptx } = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({ src: frames, trim: { end: 40 } }),
        audio({ src: tagged, trim: { end: 40 } }),
        audio({ src: m4a, trim: { end: 2800 } }),
      ),
    ),
  );
  const xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
  assert.deepEqual(
    [...xml.matchAll(/<p14:trim end="(\d+)"/gu)].map((match) => match[1]),
    ["32", "32", "1200"],
  );
  const imported = await importPptx(pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const result = await resolve(imported.document);
  assert.deepEqual(
    result.report.slides[0]?.objects.map((object) => [
      object.audio?.contentType,
      object.audio?.trim?.end,
    ]),
    [
      ["audio/mpeg", 40],
      ["audio/mpeg", 40],
      ["audio/mp4", 2800],
    ],
  );
});

it("keeps autoplay audio visible when the native show-when-stopped attribute is absent", async () => {
  const { importPptx } = await import("@officedk/pptxdk");
  const { build } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const { pptx } = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({
          src: { externalUrl: "https://example.com/tone.wav" },
          autoPlay: true,
        }),
      ),
    ),
    { capabilities: ["audio"] },
  );
  const entries = unzipSync(pptx);
  const part = "ppt/slides/slide1.xml";
  const xml = strFromU8(entries[part]!);
  assert.match(xml, /<p:audio>.*showWhenStopped="0"/u);
  entries[part] = strToU8(xml.replace(' showWhenStopped="0"', ""));
  const imported = await importPptx(zipSync(entries));
  assert.deepEqual(imported.report.diagnostics, []);
  const resolution = await resolve(imported.document);
  const object = resolution.report.slides[0]?.objects[0]?.audio;
  assert.equal(object?.autoPlay, true);
  assert.equal(object?.hideDuringShow, false);
});

it("isolates grouped and master audio and ignores graphic animation on a slide audio object", async () => {
  const { build, fade, importPptx } = await import("@officedk/pptxdk");
  const { defineSlideLayout, group, shape, slideLayout, slideMaster } =
    await import("@officedk/pptxdk/vanilla");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const src = { externalUrl: "https://example.com/tone.wav" };
  const layout = { width: 32, height: 32 };
  const nativeLayout = defineSlideLayout({ id: "layout", name: "Layout" });
  const { pptx } = await build(
    deck().append(
      slideMaster({ id: "master", name: "Master" }).append(
        slideLayout(nativeLayout),
        shape({ style: layout }),
      ),
      slide({ id: "page", layout: nativeLayout }).append(
        audio({ name: "Audio", src }),
        shape({ name: "Animated", enter: fade(), style: layout }),
        group({ style: layout }).append(shape({ style: layout })),
      ),
    ),
  );
  const entries = unzipSync(pptx);
  const slidePath = "ppt/slides/slide1.xml";
  const masterPath = "ppt/slideMasters/slideMaster1.xml";
  const xml = strFromU8(entries[slidePath]!);
  const picture = /<p:pic>.*?<\/p:pic>/u.exec(xml)?.[0];
  const audioId = picture?.match(/<p:cNvPr id="(\d+)" name="Audio"/u)?.[1];
  const shapeId = xml.match(/<p:cNvPr id="(\d+)" name="Animated"/u)?.[1];
  assert.ok(picture && audioId && shapeId);
  const groupedPicture = picture.replace(
    `id="${audioId}" name="Audio"`,
    'id="91" name="Grouped audio"',
  );
  const masterPicture = picture.replace(
    `id="${audioId}" name="Audio"`,
    'id="92" name="Master audio"',
  );
  const shapeTarget = `<p:spTgt spid="${shapeId}"`;
  assert.ok(xml.includes(shapeTarget));
  entries[slidePath] = strToU8(
    xml
      .replace("</p:grpSp>", groupedPicture + "</p:grpSp>")
      .replaceAll(shapeTarget, `<p:spTgt spid="${audioId}"`),
  );
  entries[masterPath] = strToU8(
    strFromU8(entries[masterPath]!).replace(
      "</p:spTree>",
      masterPicture + "</p:spTree>",
    ),
  );
  const imported = await importPptx(zipSync(entries));
  assert.ok(
    imported.report.diagnostics.some(
      (entry) =>
        entry.code === "unsupported-mechanism" &&
        entry.location.part === masterPath &&
        entry.localName === "pic",
    ),
  );
  assert.ok(
    imported.report.diagnostics.some(
      (entry) =>
        entry.code === "unsupported-mechanism" &&
        entry.location.part === slidePath &&
        entry.location.xpath?.includes("grpSp/") === true &&
        entry.localName === "pic",
    ),
  );
  assert.ok(
    imported.report.diagnostics.some(
      (entry) =>
        entry.code === "unsupported-mechanism" &&
        entry.location.objectId === Number(audioId) &&
        entry.mechanismHint === "graphic-motion-on-media",
    ),
    JSON.stringify(imported.report.diagnostics),
  );
  const generated = await build(imported.document);
  const regenerated = strFromU8(unzipSync(generated.pptx)[slidePath]!);
  assert.match(regenerated, /nodeType="interactiveSeq"/u);
  assert.doesNotMatch(regenerated, /presetClass="entr"/u);
  assert.equal([...regenerated.matchAll(/<a:audioFile /gu)].length, 1);
});

it("reports unsupported audio poster cropping and preserves its layout and source", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const poster = { externalUrl: "https://example.com/cover.png" };
  const { pptx } = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({
          name: "Cropped audio",
          src: { externalUrl: "https://example.com/tone.wav" },
          poster,
          style: {
            position: "absolute",
            left: 20,
            top: 50,
            width: 75,
            height: 90,
          },
        }),
      ),
    ),
  );
  const entries = unzipSync(pptx);
  const part = "ppt/slides/slide1.xml";
  const xml = strFromU8(entries[part]!);
  assert.match(xml, /<a:stretch>/u);
  entries[part] = strToU8(
    xml.replace("<a:stretch>", '<a:srcRect l="10000"/><a:stretch>'),
  );
  const imported = await importPptx(zipSync(entries));
  assert.ok(
    imported.report.diagnostics.some(
      (issue) =>
        issue.code === "compatibility-fallback" &&
        issue.preferredMechanism === "audio-poster-crop" &&
        issue.location.part === part &&
        issue.location.objectName === "Cropped audio",
    ),
  );
  const result = await resolve(imported.document);
  assert.deepEqual(result.report.slides[0]?.objects[0]?.box, {
    x: 20,
    y: 50,
    width: 75,
    height: 90,
  });
  const rebuilt = await build(imported.document);
  const relationships = strFromU8(
    unzipSync(rebuilt.pptx)["ppt/slides/_rels/slide1.xml.rels"]!,
  );
  assert.match(relationships, /https:\/\/example\.com\/cover\.png/u);
});

it("recovers malformed native volume without rejecting valid signed and padded integers", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const { pptx } = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({
          name: "Volume test",
          src: { externalUrl: "https://example.com/tone.wav" },
          volume: 0.8,
        }),
      ),
    ),
  );
  const entries = unzipSync(pptx);
  const part = "ppt/slides/slide1.xml";
  const xml = strFromU8(entries[part]!);
  assert.match(xml, /<p:cMediaNode vol="80000"/u);
  for (const volume of ["+80000", " 80000 "]) {
    entries[part] = strToU8(xml.replace('vol="80000"', `vol="${volume}"`));
    const imported = await importPptx(zipSync(entries));
    assert.deepEqual(imported.report.diagnostics, []);
    const result = await resolve(imported.document);
    assert.equal(result.report.slides[0]?.objects[0]?.audio?.volume, 0.8);
  }
  for (const volume of ["100001", "-1", "80000.1", "NaN", ""]) {
    entries[part] = strToU8(xml.replace('vol="80000"', `vol="${volume}"`));
    const imported = await importPptx(zipSync(entries));
    assert.ok(
      imported.report.diagnostics.some(
        (issue) =>
          issue.code === "invalid-xml-value" &&
          issue.disposition === "recovered" &&
          issue.attributeOrElement === "p:cMediaNode/@vol" &&
          issue.rawValue === volume &&
          issue.location.part === part &&
          issue.location.xpath?.endsWith("/p:cMediaNode/@vol") === true &&
          issue.location.objectName === "Volume test",
      ),
    );
    const result = await resolve(imported.document);
    assert.equal(result.report.slides[0]?.objects[0]?.audio?.volume, 0.5);
  }
});

it("roundtrips a literal audio name beginning with the native Morph prefix", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, unzipSync } = await import("fflate");
  const name = "!!theme";
  const initial = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({ name, src: { externalUrl: "https://example.com/a.wav" } }),
      ),
    ),
  );
  const imported = await importPptx(initial.pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const roundtrip = await build(imported.document);
  const xml = strFromU8(unzipSync(roundtrip.pptx)["ppt/slides/slide1.xml"]!);
  assert.match(xml, /<p:cNvPr [^>]*name="!!theme"/u);
});

it("reports slide-jump hyperlinks on media while retaining the media objects", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { shape, video } = await import("@officedk/pptxdk/vanilla");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const { pptx } = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({
          name: "Sound",
          src: { externalUrl: "https://example.com/tone.wav" },
        }),
        video({
          name: "Movie",
          src: { externalUrl: "https://example.com/video.mp4" },
        }),
        shape({ link: { id: "target" }, style: { width: 30, height: 30 } }),
      ),
      slide({ id: "target" }),
    ),
  );
  const part = "ppt/slides/slide1.xml";
  const entries = unzipSync(pptx);
  const xml = strFromU8(entries[part]!);
  const jump =
    /<a:hlinkClick [^>]*action="ppaction:\/\/hlinksldjump"[^>]*\/>/u.exec(
      xml,
    )?.[0];
  assert.ok(jump);
  entries[part] = strToU8(
    xml.replaceAll('<a:hlinkClick r:id="" action="ppaction://media"/>', jump),
  );
  const imported = await importPptx(zipSync(entries));
  assert.deepEqual(
    imported.report.diagnostics
      .filter(
        (issue) =>
          issue.code === "unsupported-mechanism" &&
          issue.mechanismHint === "hyperlink-on-media" &&
          issue.location.part === part &&
          issue.location.xpath?.endsWith("/a:hlinkClick"),
      )
      .map((issue) => issue.location.objectName),
    ["Sound", "Movie"],
  );
  const rebuilt = await build(imported.document);
  const rebuiltXml = strFromU8(unzipSync(rebuilt.pptx)[part]!);
  assert.equal(
    [...rebuiltXml.matchAll(/ppaction:\/\/hlinksldjump/gu)].length,
    1,
  );
  assert.equal([...rebuiltXml.matchAll(/ppaction:\/\/media/gu)].length, 2);
});

it("imports media pictures with only the modern media reference", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { createImporter, selectCapabilities } =
    await import("@officedk/pptxdk/capabilities");
  const { video } = await import("@officedk/pptxdk/vanilla");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const { pptx } = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({
          name: "Sound",
          src: Uint8Array.from(
            Buffer.from(
              "524946462c00000057415645666d74201000000001000100803e0000007d00000200100064617461080000000000000000000000",
              "hex",
            ),
          ),
        }),
        video({
          name: "Movie",
          src: { externalUrl: "https://example.com/play?id=1" },
        }),
      ),
    ),
  );
  const part = "ppt/slides/slide1.xml";
  const entries = unzipSync(pptx);
  const xml = strFromU8(entries[part]!);
  const legacyMarkers = /<a:(?:audio|video)File\b[^>]*\/>/gu;
  assert.equal([...xml.matchAll(legacyMarkers)].length, 2);
  entries[part] = strToU8(xml.replaceAll(legacyMarkers, ""));
  const archive = zipSync(entries);
  const imported = await importPptx(archive);
  assert.deepEqual(imported.report.diagnostics, []);
  const result = await resolve(imported.document);
  assert.deepEqual(
    result.report.slides[0]?.objects.map(({ kind }) => kind),
    ["audio", "video"],
  );
  const audioOnly = createImporter(
    await selectCapabilities(["audio", "image"]),
  );
  const selected = await audioOnly(archive);
  assert.ok(
    selected.report.diagnostics.some(
      (issue) =>
        issue.code === "unsupported-mechanism" &&
        issue.mechanismHint === "video" &&
        issue.location.objectName === "Movie",
    ),
  );
});

it("emits timed media commands for linked trim ends without consuming motion steps", async () => {
  const { build, fade, importPptx } = await import("@officedk/pptxdk");
  const { shape, video } = await import("@officedk/pptxdk/vanilla");
  const { validatePptx } = await import("@pptxdk/validation");
  const { strFromU8, unzipSync } = await import("fflate");
  const trim = { start: 1000, end: 2500 };
  const tailTrim = { start: 1000, end: { fromEnd: 1500 } };
  const videoSrc = { externalUrl: "https://example.com/test.mp4" };
  const audioSrc = { externalUrl: "https://example.com/test.wav" };
  const document = deck().append(
    slide({ id: "page" }).append(
      video({ src: videoSrc, trim, autoPlay: true }),
      audio({ src: audioSrc, trim }),
      audio({ src: audioSrc, trim: tailTrim, autoPlay: true, loop: true }),
      video({ src: videoSrc, trim: tailTrim, loop: true }),
      shape({ enter: fade(), style: { width: 20, height: 20 } }),
    ),
  );
  const built = await build(document);
  const inspect = async (pptx: Uint8Array) => {
    const xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
    assert.equal(
      [
        ...xml.matchAll(
          /presetID="3" presetClass="mediacall"[^>]*nodeType="withEffect"><p:stCondLst><p:cond delay="1500"\/><\/p:stCondLst><p:childTnLst><p:cmd type="call" cmd="stop"/gu,
        ),
      ].length,
      2,
    );
    assert.equal(
      [...xml.matchAll(/<p14:trim st="1000" end="1500"\/>/gu)].length,
      2,
    );
    assert.doesNotMatch(xml, /presetClass="mediacall"[^>]*repeatCount=/u);
    const validated = await validatePptx(pptx);
    assert.deepEqual(validated.errors, []);
  };
  await inspect(built.pptx);
  const imported = await importPptx(built.pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const observed = await resolve(imported.document);
  assert.deepEqual(
    observed.report.slides[0]?.objects.slice(0, 4).map(({ audio, video }) => {
      const media = audio ?? video;
      return [media?.autoPlay, media?.loop, media?.trim];
    }),
    [
      [true, false, trim],
      [false, false, trim],
      [true, true, tailTrim],
      [false, true, tailTrim],
    ],
  );
  await inspect((await build(imported.document)).pptx);
});

it("imports an unknown-duration native tail trim and preserves looping", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const trim = { start: 250 };
  const { pptx } = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({
          name: "External sound",
          src: { externalUrl: "https://example.com/wav" },
          loop: true,
          trim,
        }),
      ),
    ),
  );
  const part = "ppt/slides/slide1.xml";
  const entries = unzipSync(pptx);
  const xml = strFromU8(entries[part]!);
  assert.match(xml, /<p14:trim st="250"\/>/u);
  entries[part] = strToU8(
    xml.replace('<p14:trim st="250"/>', '<p14:trim st="250" end="1s"/>'),
  );
  const imported = await importPptx(zipSync(entries));
  assert.deepEqual(imported.report.diagnostics, []);
  const observed = await resolve(imported.document);
  const media = observed.report.slides[0]?.objects[0]?.audio;
  assert.equal(media?.loop, true);
  assert.deepEqual(media?.trim, { ...trim, end: { fromEnd: 1000 } });

  entries[part] = strToU8(
    xml.replace(
      '<p14:trim st="250"/>',
      '<p14:trim st="250" end="0.00000000001"/>',
    ),
  );
  const fractional = await importPptx(zipSync(entries));
  assert.deepEqual(fractional.report.diagnostics, []);
  const rebuilt = await build(fractional.document);
  assert.match(
    strFromU8(unzipSync(rebuilt.pptx)[part]!),
    /<p14:trim st="250" end="0\.00000000001"\/>/u,
  );
});

it("recovers a legacy absolute loop endpoint using a native tail when present", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const src = { externalUrl: "https://example.com/legacy.wav" };
  const { pptx } = await build(
    deck().append(
      slide({ id: "page" }).append(
        audio({
          name: "Legacy sound",
          src,
          autoPlay: true,
          loop: true,
          muted: true,
          volume: 0.42,
          hideDuringShow: false,
          trim: { start: 1000 },
        }),
      ),
    ),
  );
  const part = "ppt/slides/slide1.xml";
  const entries = unzipSync(pptx);
  // Older SDK versions wrote the duration on the media node itself.
  const legacy = strFromU8(entries[part]!).replace(
    'repeatCount="indefinite" fill="hold" display="0"',
    'dur="1500" repeatCount="indefinite" fill="hold" display="0"',
  );
  const expected = {
    kind: "external",
    url: src.externalUrl,
    contentType: "audio/wav",
    autoPlay: true,
    loop: true,
    muted: true,
    volume: 0.42,
    hideDuringShow: false,
    trim: { start: 1000 },
  };
  entries[part] = strToU8(legacy);
  const recovered = await importPptx(zipSync(entries));
  assert.deepEqual(
    recovered.report.diagnostics.map((issue) => [
      issue.code,
      issue.location.part,
      issue.location.objectName,
      issue.location.xpath?.endsWith("/p:audio/p:cMediaNode/p:cTn/@dur"),
      issue.code === "compatibility-fallback"
        ? issue.preferredMechanism
        : undefined,
    ]),
    [
      [
        "compatibility-fallback",
        part,
        "Legacy sound",
        true,
        "absolute-media-trim-end-with-unknown-duration-and-loop",
      ],
    ],
  );
  assert.deepEqual(
    (await resolve(recovered.document)).report.slides[0]?.objects[0]?.audio,
    expected,
  );
  await build(recovered.document);

  entries[part] = strToU8(
    legacy.replace('dur="1500" repeatCount="indefinite"', 'dur="1500"'),
  );
  const singlePlay = await importPptx(zipSync(entries));
  assert.deepEqual(singlePlay.report.diagnostics, []);
  assert.deepEqual(
    (await resolve(singlePlay.document)).report.slides[0]?.objects[0]?.audio,
    { ...expected, loop: false, trim: { start: 1000, end: 2500 } },
  );

  entries[part] = strToU8(
    legacy.replace('<p14:trim st="1000"/>', '<p14:trim st="1000" end="1200"/>'),
  );
  const native = await importPptx(zipSync(entries));
  assert.deepEqual(native.report.diagnostics, []);
  assert.deepEqual(
    (await resolve(native.document)).report.slides[0]?.objects[0]?.audio,
    { ...expected, trim: { start: 1000, end: { fromEnd: 1200 } } },
  );
});
