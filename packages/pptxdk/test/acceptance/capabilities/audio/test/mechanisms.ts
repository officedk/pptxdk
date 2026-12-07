import assert from "node:assert/strict";

import { resolve, importPptx } from "@officedk/pptxdk";
import { Audio, fade } from "@officedk/pptxdk/react";
import {
  audio,
  deck,
  shape,
  slide,
  type AudioDeclarationProps,
} from "@officedk/pptxdk/vanilla";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import { encodePng } from "../../../../helpers/png.ts";
import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Deck, Shape, Slide } from "../../../adapters.ts";
import type { ExhaustiveMechanismVerificationMap } from "../../../mechanism-verification.ts";

const source = new Uint8Array(128044);
source.set(
  Buffer.from(
    "5249464624f4010057415645666d74201000000001000100803e0000007d0000020010006461746100f40100",
    "hex",
  ),
);
const poster = { width: 24, height: 12, data: new Uint8Array(24 * 12 * 4) };
poster.data.fill(160);
const clips = [
  {
    id: "automatic",
    name: "Automatic WAV",
    src: source,
    style: { position: "absolute", left: 20, top: 20 },
    autoPlay: true,
    loop: true,
    muted: true,
    volume: 0.42,
    trim: { start: 250, end: 2800 },
  },
  {
    id: "custom",
    name: "Custom poster",
    src: source,
    poster: encodePng(poster),
    style: { position: "absolute", left: 80, top: 20 },
    hideDuringShow: false,
  },
  {
    id: "linked",
    name: "Linked audio",
    src: { externalUrl: "https://example.com/clip.mp3" },
    poster: { externalUrl: "https://example.com/poster.png" },
    style: { position: "absolute", left: 140, top: 20 },
    autoPlay: true,
    hideDuringShow: false,
    loop: true,
    trim: { start: 80, end: { fromEnd: 500 } },
  },
] as const satisfies readonly AudioDeclarationProps[];

const animatedShape = {
  id: "card",
  name: "Animated card",
  style: {
    position: "absolute",
    left: 20,
    top: 130,
    width: 40,
    height: 40,
    background: "#375ba9",
  },
  enter: fade(),
} as const;

const audioScenario: CapabilityScenario = {
  id: "mechanism-audio-roundtrip",
  capability: "audio",
  description:
    "Embedded and linked audio, visible and hidden posters, and independent media and graphic timing.",
  visualCheckpoints: [
    "Page 1 shows a custom audio poster and an offline poster placeholder beside the animated card.",
  ],
  nativeCheckpoints: [
    "Both embedded objects share one WAV asset. Automatic and separately triggered audio share a timing root with the animated card.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      createElement(
        Slide,
        { id: "clips" },
        ...clips.map((props) =>
          createElement(Audio, { ...props, key: props.id }),
        ),
        createElement(Shape, animatedShape),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      slide({ id: "clips" }).append(...clips.map(audio), shape(animatedShape)),
    );
  },
  assert({ preview, resolution }) {
    const page = resolution.slide("clips");
    assert.deepEqual(page.get("automatic").box, {
      x: 20,
      y: 20,
      width: 40,
      height: 40,
    });
    assert.deepEqual(page.get("automatic").audio, {
      kind: "embedded",
      contentType: "audio/wav",
      autoPlay: true,
      hideDuringShow: true,
      loop: true,
      muted: true,
      volume: 0.42,
      trim: { start: 250, end: 2800 },
    });
    assert.equal(page.get("custom").box?.height, 40);
    assert.equal(page.get("linked").audio?.contentType, "audio/mpeg");
    assert.deepEqual(page.get("linked").audio?.trim, clips[2].trim);
    assert.deepEqual(
      preview.pages[0]?.nodes.map((item) => item.authorId),
      ["custom", "linked", "card"],
    );
    assert.deepEqual(
      preview.pages[0]?.placeholders.map((item) => item.url),
      ["https://example.com/poster.png"],
    );
  },
  assertRelocatedRebuild(validation, pptx) {
    const xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
    assert.match(xml, /<p14:trim st="80" end="500"\/>/u);
    assert.deepEqual(
      validation.slides[0]?.objects.map(({ kind }) => kind),
      ["audio", "audio", "audio", "shape"],
    );
    assert.equal(
      validation.slides[0]?.objects[2]?.media?.externalTarget,
      "https://example.com/clip.mp3",
    );
  },
};

export const audioMechanismVerifications = {
  audio: {
    scenario: audioScenario,
    async assertNative({ stage, pptx, importedDocument }) {
      const files = unzipSync(pptx);
      const xml = strFromU8(files["ppt/slides/slide1.xml"]!);
      assert.equal((xml.match(/<p:timing>/gu) ?? []).length, 1);
      assert.equal((xml.match(/nodeType="mainSeq"/gu) ?? []).length, 1);
      assert.equal((xml.match(/nodeType="interactiveSeq"/gu) ?? []).length, 1);
      assert.equal((xml.match(/<a:audioFile /gu) ?? []).length, 3);
      assert.equal(
        (xml.match(/action="ppaction:\/\/media"/gu) ?? []).length,
        3,
      );
      assert.equal((xml.match(/cmd="playFrom\(0\.0\)"/gu) ?? []).length, 2);
      assert.match(
        xml,
        /<p:cMediaNode vol="42000" mute="1" showWhenStopped="0"><p:cTn [^>]*repeatCount="indefinite"/u,
      );
      assert.match(xml, /<p14:trim st="250" end="1200"\/>/u);
      assert.match(xml, /<p14:trim st="80" end="500"\/>/u);
      assert.equal(
        Object.keys(files).filter((path) => path.endsWith(".wav")).length,
        1,
      );
      const posterDimensions = Object.entries(files)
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
      assert.ok(posterDimensions.includes("40x40"));
      assert.ok(posterDimensions.includes("24x12"));
      if (importedDocument !== undefined) {
        const audios = importedDocument.children
          .flatMap((node) => ("children" in node ? node.children : []))
          .filter((node) => "props" in node && node.type === "audio");
        assert.equal(audios.length, 3);
        const [automatic, custom, linked] = audios;
        assert.ok(automatic && "props" in automatic);
        assert.equal(automatic.props["poster"], undefined);
        assert.ok(custom && "props" in custom);
        assert.deepEqual(custom.props["poster"], clips[1].poster);
        assert.ok(linked && "props" in linked);
        const trim = linked.props["trim"] as (typeof clips)[2]["trim"];
        assert.equal(trim.start, clips[2].trim.start);
        assert.equal(trim.end.fromEnd, clips[2].trim.end.fromEnd);
      }

      if (stage === "initial") {
        const corrupted = unzipSync(pptx);
        const slidePart = "ppt/slides/slide1.xml";
        corrupted[slidePart] = strToU8(
          strFromU8(corrupted[slidePart]!).replace(
            'st="250" end="1200"',
            'st="250" end="-1"',
          ),
        );
        const imported = await importPptx(zipSync(corrupted));
        assert.ok(
          imported.report.diagnostics.some(
            (diagnostic) =>
              diagnostic.code === "invalid-xml-value" &&
              diagnostic.disposition === "recovered" &&
              diagnostic.attributeOrElement === "p14:trim",
          ),
        );
        const recoveredResolution = await resolve(imported.document);
        const recoveredAudio = recoveredResolution.report.slides[0]?.objects
          .filter((object) => object.kind === "audio")
          .find((object) => object.audio?.trim !== undefined);
        assert.deepEqual(recoveredAudio?.audio?.trim, { start: 250 });
      }
    },
    assertPaint({ initial, roundtrip }) {
      assert.equal(initial.pages[0]?.svg, roundtrip.pages[0]?.svg);
    },
  },
} satisfies Pick<ExhaustiveMechanismVerificationMap, "audio">;
