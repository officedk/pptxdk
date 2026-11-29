import assert from "node:assert/strict";

import { resolve } from "@officedk/pptxdk";
import { box as layoutBox, deck, slide, video } from "@officedk/pptxdk/vanilla";
import { it } from "vitest";

it("resolves an embedded MP4 at the default poster size", async () => {
  const resolution = await resolve(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "page" }).append(
        layoutBox({ style: { width: 320, height: 180 } }).append(
          video({
            id: "clip",
            src: new Uint8Array(
              Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
            ),
          }),
        ),
      ),
    ),
  );
  const clip = resolution.slide("page").get("clip");
  assert.equal(clip.kind, "video");
  assert.deepEqual(clip.box, { x: 0, y: 0, width: 320, height: 180 });
  assert.equal(clip.video?.contentType, "video/mp4");
});

it("writes a media picture and standalone playback without the image or motion capabilities", async () => {
  const { build } = await import("@officedk/pptxdk/build");
  const { strFromU8, unzipSync } = await import("fflate");
  const { pptx } = await build(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "page" }).append(
        video({
          src: { externalUrl: "https://example.com/clip.mp4" },
          loop: true,
        }),
      ),
    ),
    { capabilities: ["video"] },
  );
  const slideXml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
  assert.match(slideXml, /<a:videoFile /u);
  assert.match(slideXml, /<p14:media .*r:link=/u);
  assert.match(
    slideXml,
    /<p:seq concurrent="1" nextAc="seek"><p:cTn id="\d+" dur="indefinite" nodeType="mainSeq"\/><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt\/><\/p:tgtEl><\/p:cond><\/p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt\/><\/p:tgtEl><\/p:cond><\/p:nextCondLst><\/p:seq>/u,
  );
  assert.match(slideXml, /nodeType="interactiveSeq"/u);
  assert.match(
    slideXml,
    /<p:video><p:cMediaNode[^]*?repeatCount="indefinite"/u,
  );
});

it("imports embedded and linked videos without materializing the default poster", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const src = new Uint8Array(
    Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
  );
  const { pptx } = await build(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "page" }).append(
        video({ src, name: "Embedded", loop: true, muted: true, volume: 0.65 }),
        video({
          src: { externalUrl: "https://example.com/clip.mp4" },
          name: "Linked",
        }),
      ),
    ),
  );
  const pending = importPptx(pptx);
  pptx.fill(0);
  const imported = await pending;
  assert.deepEqual(imported.report.diagnostics, []);
  const page = await resolve(imported.document);
  assert.deepEqual(
    page.report.slides[0]?.objects.map((item) => item.video),
    [
      {
        kind: "embedded",
        contentType: "video/mp4",
        autoPlay: false,
        loop: true,
        muted: true,
        volume: 0.65,
      },
      {
        kind: "external",
        url: "https://example.com/clip.mp4",
        contentType: "video/mp4",
        autoPlay: false,
        loop: false,
        muted: false,
        volume: 1,
      },
    ],
  );
  const importedPage = imported.document.children.find(
    (item) => "type" in item && item.type === "slide",
  );
  assert.ok(importedPage !== undefined && "children" in importedPage);
  assert.ok(
    importedPage.children.every(
      (item) => !("props" in item) || item.props["poster"] === undefined,
    ),
  );
});

it("rejects absolute loop endpoints when the media duration is unknown", async () => {
  const { BuildError } = await import("@officedk/pptxdk");
  for (const src of [
    { externalUrl: "https://example.com/clip.mp4" },
    new Uint8Array(
      Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
    ),
  ]) {
    await assert.rejects(
      resolve(
        deck({ width: 640, height: 360 }).append(
          slide({ id: "page" }).append(
            video({ src, loop: true, trim: { start: 250, end: 2800 } }),
          ),
        ),
      ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (diagnostic) =>
            diagnostic.code === "invalid-prop" &&
            diagnostic.field === "trim.end" &&
            diagnostic.path.endsWith("/trim.end") &&
            /trim\.end.*fromEnd/u.test(diagnostic.message),
        ),
    );
  }
});

it("converts author and native trim endpoints using the movie duration", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  // ISO BMFF test header: the mvhd box declares 4,000 ticks at 1,000 Hz.
  const src = new Uint8Array(
    Buffer.from(
      "000000146674797069736f6d000000006d703431" +
        "000000246d6f6f760000001c6d766864000000000000000000000000000003e800000fa0",
      "hex",
    ),
  );
  const { pptx } = await build(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "page" }).append(
        video({ src, trim: { start: 250, end: 2800 } }),
        video({
          src,
          loop: true,
          trim: { start: 250, end: { fromEnd: 1500 } },
        }),
      ),
    ),
  );
  const files = unzipSync(pptx);
  const path = "ppt/slides/slide1.xml";
  const xml = strFromU8(files[path]!);
  assert.match(xml, /<p14:trim st="250" end="1200"\/>/u);
  assert.match(xml, /<p14:trim st="250" end="1500"\/>/u);
  files[path] = strToU8(xml.replace('end="1200"', 'end="1400"'));
  const imported = await importPptx(zipSync(files));
  assert.deepEqual(imported.report.diagnostics, []);
  const resolved = await resolve(imported.document);
  assert.deepEqual(
    resolved.report.slides[0]?.objects.map(({ video }) => video?.trim),
    [
      { start: 250, end: 2600 },
      { start: 250, end: 2500 },
    ],
  );

  for (const [nativeTail, endpoint] of [
    ["1ns", 3999.999999],
    ["0.000000000000001", { fromEnd: 0.000000000000001 }],
  ] as const) {
    files[path] = strToU8(xml.replace('end="1200"', `end="${nativeTail}"`));
    const imported = await importPptx(zipSync(files));
    assert.deepEqual(imported.report.diagnostics, []);
    const resolved = await resolve(imported.document);
    assert.deepEqual(resolved.report.slides[0]?.objects[0]?.video?.trim, {
      start: 250,
      end: endpoint,
    });
  }
});

it("rejects invalid trim intervals with a known clip duration", async () => {
  const { BuildError } = await import("@officedk/pptxdk");
  const src = new Uint8Array(
    Buffer.from(
      "000000146674797069736f6d000000006d703431" +
        "000000246d6f6f760000001c6d766864000000000000000000000000000003e800000fa0",
      "hex",
    ),
  );
  for (const trim of [
    { start: -1 },
    { start: 4000 },
    { end: 0 },
    { end: 4001 },
    { end: Infinity },
    { end: { fromEnd: -1 } },
    { end: { fromEnd: NaN } },
    { end: { fromEnd: 4001 } },
    { start: 250, end: { fromEnd: 3750 } },
  ]) {
    await assert.rejects(
      resolve(
        deck().append(slide({ id: "page" }).append(video({ src, trim }))),
      ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some(({ code }) => code === "invalid-prop"),
    );
  }
});

it("recovers an offline trim endpoint only when the media has native trim metadata", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const { pptx } = await build(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "page" }).append(
        video({
          src: { externalUrl: "https://example.com/clip.mp4" },
          trim: { end: 2800 },
        }),
      ),
    ),
  );
  const imported = await importPptx(pptx);
  const resolved = await resolve(imported.document);
  assert.deepEqual(resolved.report.slides[0]?.objects[0]?.video?.trim, {
    end: 2800,
  });

  const files = unzipSync(pptx);
  const path = "ppt/slides/slide1.xml";
  const xml = strFromU8(files[path]!);
  assert.match(xml, /<p14:trim\/>/u);
  files[path] = strToU8(xml.replace("<p14:trim/>", ""));
  const untrimmed = await importPptx(zipSync(files));
  const roundtrip = await resolve(untrimmed.document);
  assert.equal(roundtrip.report.slides[0]?.objects[0]?.video?.trim, undefined);
});

it("reports typed errors for unsupported video data, hosts, motion, and targets", async () => {
  const { BuildError, build, fade, targets } = await import("@officedk/pptxdk");
  const {
    box,
    group,
    step,
    motionScope,
    createMotionScopeHandle,
    slideMaster,
    slideLayout,
    defineSlideLayout,
  } = await import("@officedk/pptxdk/vanilla");
  const { build: buildSelected } = await import("@officedk/pptxdk/build");
  const makeDeck = () => deck({ width: 640, height: 360 });
  const makeSlide = () => slide({ id: "page" });
  const src = { externalUrl: "https://example.com/clip.mp4" };
  const typed = (code: string) => (error: unknown) =>
    error instanceof BuildError &&
    error.diagnostics.some((issue) => issue.code === code);

  for (const data of [
    new Uint8Array(),
    Uint8Array.of(0, 0, 0, 32, 102, 116, 121, 112),
    Uint8Array.of(137, 80, 78, 71),
  ]) {
    await assert.rejects(
      build(makeDeck().append(makeSlide().append(video({ src: data })))),
      typed("invalid-resource"),
    );
  }
  for (const host of [
    group({}),
    step({}),
    motionScope(createMotionScopeHandle()),
    box({ enter: fade() }),
  ]) {
    host.append(video({ src }));
    await assert.rejects(
      build(makeDeck().append(makeSlide().append(host))),
      typed("invalid-structure"),
    );
  }
  const withMotion = { src, enter: fade() };
  await assert.rejects(
    build(makeDeck().append(makeSlide().append(video(withMotion)))),
    typed("invalid-structure"),
  );

  const master = slideMaster({ id: "master", name: "Master" });
  const layout = slideLayout(
    defineSlideLayout({ id: "layout", name: "Layout" }),
  );
  for (const canvas of [master, layout]) {
    canvas.append(video({ src }));
    const owner =
      canvas === master
        ? master
        : slideMaster({ id: "master", name: "Master" }).append(layout);
    await assert.rejects(
      build(makeDeck().append(owner, makeSlide())),
      typed("invalid-structure"),
    );
  }
  await assert.rejects(
    build(makeDeck().append(makeSlide().append(video({ src }))), {
      target: targets.baselineOnly,
    }),
    typed("target-violation"),
  );
  await assert.rejects(
    buildSelected(makeDeck().append(makeSlide().append(video({ src }))), {
      capabilities: [],
    }),
    typed("missing-capability"),
  );
});

it("writes the SDK volume explicitly and recovers the native default when omitted", async () => {
  const { build, importPptx } = await import("@officedk/pptxdk");
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  const { pptx } = await build(
    deck({ width: 640, height: 360 }).append(
      slide({ id: "page" }).append(
        video({ src: { externalUrl: "https://example.com/clip.mp4" } }),
      ),
    ),
  );
  const entries = unzipSync(pptx);
  const part = "ppt/slides/slide1.xml";
  const xml = strFromU8(entries[part]!);
  assert.match(xml, /<p:cMediaNode vol="100000">/u);
  entries[part] = strToU8(
    xml.replace('<p:cMediaNode vol="100000">', "<p:cMediaNode>"),
  );
  const imported = await importPptx(zipSync(entries));
  const resolution = await resolve(imported.document);
  assert.equal(resolution.report.slides[0]?.objects[0]?.video?.volume, 0.5);
});
