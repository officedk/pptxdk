import assert from "node:assert/strict";

import { resolve } from "@officedk/pptxdk";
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
  const { strFromU8, unzipSync } = await import("fflate");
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
});

it("reports typed build errors for unsupported audio files, placements, and properties", async () => {
  const { BuildError, build, fade, targets } = await import("@officedk/pptxdk");
  const { build: buildSelected } = await import("@officedk/pptxdk/build");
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
          slide({ id: "page" }).append(host.append(audio({ src }))),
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
    slideMaster({ id: "master", name: "Master" }).append(audio({ src })),
    slideMaster({ id: "master", name: "Master" }).append(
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
  const { build } = await import("@officedk/pptxdk/build");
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
