import assert from "node:assert/strict";

import { describe, it } from "vitest";

import { videoDeclarationPropsSchema } from "#/capabilities/shared/media-schemas.ts";
import { detectVideo } from "#/capabilities/video/video-source.ts";
import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  deck,
  paragraph,
  preset,
  slide,
  slideLayout,
  slideMaster,
  video,
} from "#/document/document.ts";
import { createResolver, emit } from "#/document/stages.ts";
import { CommonContainer } from "#/kernel/document.ts";
import { BuildError, createMorphScope, targets } from "#/kernel/index.ts";

const sampleMp4Bytes = new Uint8Array([
  0, 0, 0, 20, 0x66, 0x74, 0x79, 0x70, 0x69, 0x73, 0x6f, 0x6d, 0, 0, 2, 0, 0x69,
  0x73, 0x6f, 0x6d,
]);

describe("video capability schema and codegen", () => {
  it("validates VideoDeclarationProps and rejects unsupported link and hideDuringShow properties", () => {
    const scope = createMorphScope();
    const valid = videoDeclarationPropsSchema.parse({
      id: "demo",
      src: sampleMp4Bytes,
      morphKey: scope.handle("hero"),
      fit: "cover",
      crop: { left: 0.05, right: 0.05 },
      geometry: preset("roundRect", { adj: 15000 }),
      autoPlay: true,
      loop: true,
      muted: true,
      style: {
        position: "absolute",
        left: 40,
        top: 60,
        width: 320,
        height: 180,
        border: { color: "#0F172A", width: 2 },
      },
    });
    assert.equal(valid.id, "demo");
    assert.equal(valid.fit, "cover");

    assert.equal(
      videoDeclarationPropsSchema.safeParse({
        src: sampleMp4Bytes,
        link: { url: "https://example.com" },
      }).success,
      false,
    );
    assert.equal(
      videoDeclarationPropsSchema.safeParse({
        src: sampleMp4Bytes,
        hideDuringShow: true,
      }).success,
      false,
    );
    assert.equal(
      videoDeclarationPropsSchema.safeParse({
        src: sampleMp4Bytes,
        trim: { start: 500, end: 200 },
      }).success,
      false,
    );
  });

  it("disambiguates reserved video identifiers and rejects invalid video nodes in codegen", () => {
    const generate = createCodegen(documentCapabilities);

    const validDoc = deck().append(
      slideMaster({ id: "Video", name: "Video" }).append(
        slideLayout({ id: "video", name: "video" }),
      ),
      slide({ id: "s1" }).append(
        video({
          id: "clip",
          src: sampleMp4Bytes,
          fit: "contain",
          style: { width: 320, height: 180 },
        }),
      ),
    );
    const reactResult = generate(validDoc, { target: "react" });
    const reactSource = reactResult.files[reactResult.entry] as string;
    assert.doesNotMatch(reactSource, /function Video\s*\(/u);
    assert.match(reactSource, /function Video2\s*\(/u);

    const vanillaResult = generate(validDoc, { target: "vanilla" });
    const vanillaSource = vanillaResult.files[vanillaResult.entry] as string;
    assert.doesNotMatch(vanillaSource, /const video\s*=/u);
    assert.match(vanillaSource, /const video2\s*=/u);

    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(
              video({
                id: "vLoopEnd",
                src: { externalUrl: "https://example.com/clip.mp4" },
                loop: true,
                trim: { start: 0, end: 500 },
              }),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path ===
          "deck/slide[s1]/video[vLoopEnd]@trim.end",
    );

    assert.throws(
      () =>
        generate(
          deck().append(
            slide({ id: "s1" }).append(
              video({
                id: "vPoster",
                src: sampleMp4Bytes,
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

    const withChildren = new CommonContainer("video", "video", {
      id: "v1",
      src: sampleMp4Bytes,
      // @ts-expect-error Exercise invalid placement supplied at runtime.
    }).append(paragraph("illegal"));
    assert.throws(
      () =>
        generate(deck().append(slide({ id: "s1" }).append(withChildren)), {
          target: "react",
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
              video({
                id: "v2",
                src: sampleMp4Bytes,
                trim: { start: 800, end: 200 },
              }),
            ),
          ),
          { target: "vanilla" },
        ),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value",
    );
  });

  it("detects MP4 BMFF brands in memory, rejects QuickTime/M4A/WAV containers, and enforces p14 target emission", async () => {
    assert.equal(detectVideo(sampleMp4Bytes)?.contentType, "video/mp4");
    const quickTimeBytes = new Uint8Array([
      0, 0, 0, 20, 0x66, 0x74, 0x79, 0x70, 0x71, 0x74, 0x20, 0x20, 0, 0, 2, 0,
      0x69, 0x73, 0x6f, 0x6d,
    ]);
    assert.equal(detectVideo(quickTimeBytes), undefined);
    const m4aBytes = new Uint8Array([
      0, 0, 0, 20, 0x66, 0x74, 0x79, 0x70, 0x4d, 0x34, 0x41, 0x20, 0, 0, 0, 0,
      0x69, 0x73, 0x6f, 0x6d,
    ]);
    assert.equal(detectVideo(m4aBytes), undefined);
    assert.equal(
      detectVideo(new Uint8Array([0x52, 0x49, 0x46, 0x46])),
      undefined,
    );

    const resolve = createResolver(documentCapabilities);
    await assert.rejects(
      async () =>
        resolve(
          deck().append(
            slide({ id: "s1" }).append(
              video({ id: "v1", src: quickTimeBytes }),
            ),
          ),
        ),
      (error: unknown) => error instanceof BuildError,
    );

    const resolution = await resolve(
      deck().append(
        slide({ id: "s1" }).append(video({ id: "v1", src: sampleMp4Bytes })),
      ),
    );
    await assert.rejects(
      async () => emit(resolution, { target: targets.baselineOnly }),
      (error: unknown) => error instanceof BuildError,
    );
  });
});
