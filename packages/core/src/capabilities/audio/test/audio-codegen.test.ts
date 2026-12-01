import assert from "node:assert/strict";

import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { detectAudio } from "#/capabilities/audio/audio-source.ts";
import { audioDeclarationPropsSchema } from "#/capabilities/shared/media-schemas.ts";
import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  audio,
  deck,
  defineSlideLayout,
  paragraph,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "#/document/document.ts";
import { createImporter, createResolver, emit } from "#/document/stages.ts";
import { CommonContainer, CommonNode } from "#/kernel/document.ts";
import { BuildError, targets } from "#/kernel/index.ts";

// 1000ms PCM WAV (sampleRate=4, byteRate=4, dataLength=4) for pure-memory trim duration checks.
const sampleWavBytes = new Uint8Array(
  Buffer.from(
    "524946462800000057415645666d74201000000001000100040000000400000001000800646174610400000080808080",
    "hex",
  ),
);

describe("audio capability schema and codegen", () => {
  it("validates AudioDeclarationProps with LayoutStyle and rejects image-only visual styles in schema and resolve", async () => {
    const valid = audioDeclarationPropsSchema.parse({
      id: "narration",
      src: sampleWavBytes,
      autoPlay: true,
      hideDuringShow: false,
      volume: 0.75,
      trim: { start: 0, end: { fromEnd: 100 } },
      style: { position: "absolute", left: 24, top: 32, width: 48, height: 48 },
    });
    assert.equal(valid.id, "narration");
    assert.equal(valid.hideDuringShow, false);

    assert.equal(
      audioDeclarationPropsSchema.safeParse({
        src: sampleWavBytes,
        style: { border: { color: "#000000", width: 1 } },
      }).success,
      false,
    );
    assert.equal(
      audioDeclarationPropsSchema.safeParse({
        src: sampleWavBytes,
        placeholder: "body",
      }).success,
      false,
    );
    assert.equal(
      audioDeclarationPropsSchema.safeParse({
        src: sampleWavBytes,
        volume: 1.5,
      }).success,
      false,
    );

    const resolve = createResolver(documentCapabilities);
    await assert.rejects(
      async () =>
        resolve(
          deck().append(
            slide({ id: "s1" }).append(
              audio({
                src: sampleWavBytes,
                style: { border: { color: "#000000", width: 1 } } as never,
              }),
            ),
          ),
        ),
      (error: unknown) => error instanceof BuildError,
    );
  });

  it("disambiguates reserved identifiers and rejects invalid audio nodes in codegen", () => {
    const generate = createCodegen(documentCapabilities);

    const validDoc = deck().append(
      slideMaster({ id: "Audio", name: "Audio" }).append(
        slideLayout({ id: "Comment", name: "Comment" }),
      ),
      slide({ id: "s1" }).append(
        audio({
          id: "bgm",
          src: sampleWavBytes,
          autoPlay: true,
          trim: { start: 0, end: { fromEnd: 200 } },
          style: { position: "absolute", left: 12, top: 16 },
        }),
      ),
    );
    const reactResult = generate(validDoc, { target: "react" });
    const reactSource = reactResult.files[reactResult.entry] as string;
    assert.doesNotMatch(reactSource, /function Audio\s*\(/u);
    assert.match(reactSource, /function Audio2\s*\(/u);

    const vanillaResult = generate(validDoc, { target: "vanilla" });
    const vanillaSource = vanillaResult.files[vanillaResult.entry] as string;
    assert.doesNotMatch(vanillaSource, /const audio\s*=/u);
    assert.match(vanillaSource, /const audio2\s*=/u);

    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(
              audio({
                id: "aTrim",
                src: sampleWavBytes,
                trim: { start: 0, end: { fromEnd: 2000 } },
              }),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path === "deck/slide[s1]/audio[aTrim]@trim",
    );

    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(
              audio({
                id: "aPoster",
                src: sampleWavBytes,
                poster: { externalUrl: "" },
              }),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0].field === "poster",
    );

    const withChildren = new CommonContainer("audio", "audio", {
      id: "a1",
      src: sampleWavBytes,
      // @ts-expect-error Exercise invalid placement supplied at runtime.
    }).append(paragraph("illegal"));
    assert.throws(
      () =>
        generate(deck().append(slide({ id: "s1" }).append(withChildren)), {
          target: "vanilla",
        }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document",
    );

    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(
              audio({
                id: "a2",
                src: sampleWavBytes,
                link: { url: "https://example.com" },
              } as never),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document" &&
        error.diagnostics[0]?.path === "deck/slide[s1]/audio[a2]@link",
    );

    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(audio({ id: "a3" } as never)),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) => error instanceof CodegenError,
    );

    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(
              audio({
                id: "a4",
                src: sampleWavBytes,
                volume: 2,
              }),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value",
    );

    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(
              audio({
                id: "a5",
                src: sampleWavBytes,
                style: { border: { color: "#000000", width: 2 } } as never,
              }),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path === "deck/slide[s1]/audio[a5]@style",
    );
  });

  it("unbinds external audio carrying <p:ph> with materialized 5-layer coordinates without claiming the layout placeholder slot", async () => {
    const bodyLayout = defineSlideLayout({
      id: "bodyLayout",
      name: "BodyLayout",
      placeholders: {
        bodySlot: {
          type: "body",
          idx: 1,
          geometry: "roundRect",
          style: {
            left: 100,
            top: 120,
            width: 320,
            height: 180,
            border: { color: "#2563EB", width: 2 },
          },
        },
      },
    });
    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(
      deck({ width: 960, height: 540 }).append(
        slideMaster({ id: "m1" }).append(slideLayout(bodyLayout)),
        slide({ id: "s1", layout: bodyLayout }).append(
          audio({
            id: "a1",
            src: sampleWavBytes,
            autoPlay: true,
            style: {
              position: "absolute",
              left: 16,
              top: 24,
              width: 40,
              height: 40,
            },
          }),
          text("Real body content", {
            id: "realBody",
            placeholder: "bodySlot",
          }),
        ),
      ),
    );
    const { pptx } = await emit(resolution);
    const archive = unzipSync(pptx);
    const slideXml = strFromU8(archive["ppt/slides/slide1.xml"]!);
    // Inject <p:ph type="body" idx="1"/> into the audio <p:pic>'s <p:nvPr> and strip its local <a:xfrm>
    // so coordinates must materialize from the layout placeholder without stealing bodySlot from realBody.
    const mutatedSlideXml = slideXml
      .replace(/(<p:pic>[\s\S]*?<p:nvPr>)/u, '$1<p:ph type="body" idx="1"/>')
      .replace(/(<p:pic>[\s\S]*?<p:spPr>)<a:xfrm>[\s\S]*?<\/a:xfrm>/u, "$1");
    archive["ppt/slides/slide1.xml"] = strToU8(mutatedSlideXml);

    const imported = await createImporter(documentCapabilities)(
      zipSync(archive),
    );
    const importedSlide = imported.document.children.find(
      (child): child is CommonContainer => child.type === "slide",
    )!;
    const importedAudio = importedSlide.children.find(
      (child): child is CommonNode =>
        child instanceof CommonNode && child.type === "audio",
    );
    const importedText = importedSlide.children.find(
      (child): child is CommonNode =>
        child instanceof CommonNode && child.type === "text",
    );

    assert.ok(importedAudio, "Expected audio node to be preserved");
    assert.equal(importedAudio.props["placeholder"], undefined);
    assert.equal(importedAudio.props["autoPlay"], true);
    assert.equal(importedAudio.props["poster"], undefined);
    assert.deepEqual(
      { ...(importedAudio.props["style"] as Record<string, unknown>) },
      {
        position: "absolute",
        left: 100,
        top: 120,
        width: 320,
        height: 180,
      },
    );

    assert.ok(importedText, "Expected real body text node to remain");
    assert.equal(importedText.props["placeholder"], "body");

    const audioUnbindDiag = imported.report.diagnostics.find(
      (d) =>
        d.code === "compatibility-fallback" &&
        d.preferredMechanism === "placeholder" &&
        d.selectedFallback === "audio",
    );
    assert.ok(
      audioUnbindDiag,
      `Expected placeholder unbind diagnostic for audio, got: ${JSON.stringify(imported.report.diagnostics)}`,
    );
    if (audioUnbindDiag.code === "compatibility-fallback") {
      assert.deepEqual(audioUnbindDiag.loss, {
        lost: "master-layout-inheritance",
        retainedAs: "audio",
      });
    }
    assert.equal(imported.report.diagnostics.length, 1);
  });

  it("detects WAV, MP3, and M4A magic headers in memory, rejects non-audio containers, and enforces p14 target emission", async () => {
    assert.equal(detectAudio(sampleWavBytes)?.contentType, "audio/wav");
    const sampleMp3Id3 = new Uint8Array([
      0x49, 0x44, 0x33, 0x03, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xff, 0xfb,
      0x90, 0x64,
    ]);
    assert.equal(detectAudio(sampleMp3Id3)?.contentType, "audio/mpeg");
    const sampleM4a = new Uint8Array([
      0, 0, 0, 20, 0x66, 0x74, 0x79, 0x70, 0x4d, 0x34, 0x41, 0x20, 0, 0, 0, 0,
      0x4d, 0x34, 0x41, 0x20,
    ]);
    assert.equal(detectAudio(sampleM4a)?.contentType, "audio/mp4");
    const mp4Video = new Uint8Array([
      0, 0, 0, 20, 0x66, 0x74, 0x79, 0x70, 0x69, 0x73, 0x6f, 0x6d, 0, 0, 2, 0,
      0x69, 0x73, 0x6f, 0x6d,
    ]);
    assert.equal(detectAudio(mp4Video), undefined);
    assert.equal(detectAudio(new Uint8Array([1, 2, 3, 4])), undefined);

    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(
      deck().append(
        slide({ id: "s1" }).append(audio({ id: "a1", src: sampleWavBytes })),
      ),
    );
    await assert.rejects(
      async () => emit(resolution, { target: targets.baselineOnly }),
      (error: unknown) => error instanceof BuildError,
    );
  });
});
