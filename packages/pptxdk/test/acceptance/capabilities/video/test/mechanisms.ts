import assert from "node:assert/strict";

import { defineSlideLayout } from "@officedk/pptxdk";
import { Video } from "@officedk/pptxdk/react";
import {
  deck,
  slide,
  slideLayout,
  slideMaster,
  video,
  type VideoDeclarationProps,
} from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync } from "fflate";
import { createElement } from "react";

import { encodePng } from "../../../../helpers/png.ts";
import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Deck, Slide, SlideLayout, SlideMaster } from "../../../adapters.ts";
import type { ExhaustiveMechanismVerificationMap } from "../../../mechanism-verification.ts";

const src = new Uint8Array(
  Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
);
const poster = { width: 24, height: 12, data: new Uint8Array(24 * 12 * 4) };
poster.data.fill(255);
const clips = [
  {
    id: "movie",
    name: "Movie",
    src,
    style: { position: "absolute", left: 20, top: 20, width: 240 },
    loop: true,
    muted: true,
    volume: 0.65,
  },
  {
    id: "custom",
    name: "Custom",
    src,
    poster: encodePng(poster),
    style: { position: "absolute", left: 20, top: 170, width: 112, height: 92 },
    geometry: "ellipse",
    fit: "cover",
  },
  {
    id: "linked",
    name: "Linked",
    src: { externalUrl: "https://example.com/video.mp4" },
    poster: { externalUrl: "https://example.com/poster.png" },
    style: { position: "absolute", left: 300, top: 20, height: 90 },
    loop: true,
    trim: { start: 1000, end: { fromEnd: 1500 } },
  },
] as const satisfies readonly VideoDeclarationProps[];

const videoScenario: CapabilityScenario = {
  id: "mechanism-video-roundtrip",
  capability: "video",
  description:
    "Embedded and linked MP4 video with default, custom, and offline posters.",
  visualCheckpoints: [
    "Page 1 shows a default poster, a cropped poster and one external poster placeholder.",
  ],
  nativeCheckpoints: [
    "All videos have native playback, and the two embedded videos share one MP4 part.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "clips" },
        ...clips.map((props) =>
          createElement(Video, { ...props, key: props.id }),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "clips" }).append(...clips.map(video)),
    );
  },
  assert({ preview, resolution }) {
    const page = resolution.slide("clips");
    assert.equal(page.get("movie").box?.height, 135);
    assert.equal(page.get("linked").box?.width, 160);
    assert.deepEqual(page.get("linked").video?.trim, clips[2].trim);
    assert.equal(page.get("custom").video?.contentType, "video/mp4");
    assert.deepEqual(
      preview.pages[0]?.placeholders.map((item) => item.url),
      ["https://example.com/poster.png"],
    );
  },
};

const layout = defineSlideLayout({
  id: "media-slots",
  name: "Media Slots",
  placeholders: {
    media: {
      type: "media",
      idx: 5,
      style: {
        position: "absolute",
        left: 20,
        top: 32,
        width: 160,
        height: 90,
      },
    },
    content: {
      type: "content",
      idx: 6,
      style: {
        position: "absolute",
        left: 220,
        top: 32,
        width: 160,
        height: 90,
      },
    },
    object: {
      type: "obj",
      idx: 7,
      style: {
        position: "absolute",
        left: 420,
        top: 32,
        width: 160,
        height: 90,
      },
    },
  },
});
const slotVideo = { src, autoPlay: true } as const;

const videoPlaceholderScenario: CapabilityScenario = {
  id: "mechanism-video-placeholder-roundtrip",
  capability: "video",
  description:
    "Video fills media, content and object slots declared by a native layout.",
  visualCheckpoints: [
    "Page 1 shows three video posters positioned by the slide layout.",
  ],
  nativeCheckpoints: [
    "Each video retains its placeholder relationship and inherited transform.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        SlideMaster,
        { id: "media-master", name: "Media Master" },
        createElement(SlideLayout, { layout }),
      ),
      createElement(Slide, {
        id: "slots",
        layout,
        placeholders: {
          media: createElement(Video, slotVideo),
          content: createElement(Video, slotVideo),
          object: createElement(Video, slotVideo),
        },
      }),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slideMaster({ id: "media-master", name: "Media Master" }).append(
        slideLayout(layout),
      ),
      slide({
        id: "slots",
        layout,
        placeholders: {
          media: video(slotVideo),
          content: video(slotVideo),
          object: video(slotVideo),
        },
      }),
    );
  },
  assert({ validation }) {
    assert.deepEqual(
      validation.slides[0]?.objects.map((object) => object.kind),
      ["video", "video", "video"],
    );
  },
};

export const videoMechanismVerifications = {
  video: {
    scenario: videoScenario,
    assertNative({ pptx, validation, importedDocument }) {
      const files = unzipSync(pptx);
      const xml = strFromU8(files["ppt/slides/slide1.xml"]!);
      assert.equal((xml.match(/<p:timing>/gu) ?? []).length, 1);
      assert.equal((xml.match(/nodeType="interactiveSeq"/gu) ?? []).length, 3);
      assert.match(xml, /<p:cMediaNode vol="65000" mute="1"/u);
      assert.match(xml, /<p14:trim st="1000" end="1500"\/>/u);
      assert.equal(
        Object.keys(files).filter((path) => path.endsWith(".mp4")).length,
        1,
      );
      const objects = validation.slides[0]?.objects ?? [];
      assert.deepEqual(
        objects.map((object) => object.kind),
        ["video", "video", "video"],
      );
      assert.equal(objects[1]?.geometry, "ellipse");
      assert.deepEqual(objects[1]?.crop, { left: 19565, right: 19565 });
      assert.equal(
        objects[2]?.media?.externalTarget,
        "https://example.com/video.mp4",
      );
      const pngDimensions = Object.entries(files)
        .filter(
          ([path]) => path.startsWith("ppt/media/") && path.endsWith(".png"),
        )
        .map(([, bytes]) => {
          assert.deepEqual(
            bytes.subarray(0, 8),
            Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10),
          );
          const view = new DataView(
            bytes.buffer,
            bytes.byteOffset,
            bytes.byteLength,
          );
          return `${view.getUint32(16)}x${view.getUint32(20)}`;
        });
      assert.ok(pngDimensions.includes("320x180"));
      assert.ok(pngDimensions.includes("24x12"));
      if (importedDocument !== undefined) {
        const nodes = importedDocument.children.flatMap((node) =>
          "children" in node ? node.children : [],
        );
        const primary = nodes.find(
          (node) => "props" in node && node.props["name"] === "Movie",
        );
        assert.ok(primary !== undefined && "props" in primary);
        assert.equal(primary.props["poster"], undefined);
      }
    },
    assertPaint({ initial, roundtrip }) {
      assert.equal(initial.pages[0]?.svg, roundtrip.pages[0]?.svg);
    },
  },
  "video-placeholder": {
    scenario: videoPlaceholderScenario,
    assertNative({ pptx, validation }) {
      const xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
      assert.equal((xml.match(/nodeType="mainSeq"/gu) ?? []).length, 1);
      assert.equal((xml.match(/cmd="playFrom\(0\.0\)"/gu) ?? []).length, 3);
      assert.doesNotMatch(xml, /nodeType="clickEffect"/u);
      const objects = validation.slides[0]?.objects ?? [];
      assert.deepEqual(
        objects.map((object) => object.placeholder?.idx),
        [5, 6, 7],
      );
      assert.deepEqual(
        objects.map((object) => object.hasLocalTransform),
        [false, false, false],
      );
    },
    assertPaint({ initial, roundtrip }) {
      assert.equal(initial.pages[0]?.svg, roundtrip.pages[0]?.svg);
    },
  },
} satisfies Pick<
  ExhaustiveMechanismVerificationMap,
  "video" | "video-placeholder"
>;
