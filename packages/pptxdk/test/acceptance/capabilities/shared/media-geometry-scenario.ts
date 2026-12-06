import assert from "node:assert/strict";

import { type CommonNode, type Geometry } from "@officedk/pptxdk";
import { deck, image, slide, video } from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import { presetGeometryTuple } from "../../../helpers/preset-geometries.ts";
import type { CapabilityScenario } from "../../acceptance-runner.ts";
import { Deck, Image, Slide } from "../../adapters.ts";

const png = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    "base64",
  ),
);
const mp4 = Uint8Array.from(
  Buffer.from("000000146674797069736f6d000000006d703431", "hex"),
);

const customGeometry: Geometry = {
  type: "custom",
  width: 100,
  height: 100,
  paths: [
    {
      commands: [
        { op: "M", x: 0, y: 0 },
        { op: "L", x: 100, y: 0 },
        {
          op: "C",
          x1: 100,
          y1: 0,
          x2: 100,
          y2: 100,
          x: 50,
          y: 100,
        },
        { op: "Q", x1: 25, y1: 100, x: 0, y: 50 },
        { op: "Z" },
      ],
    },
  ],
};

function frame(index: number) {
  return {
    position: "absolute" as const,
    left: 4 + (index % 20) * 50,
    top: 4 + Math.floor(index / 20) * 24,
    width: 40,
    height: 18,
  };
}

function document(): CommonNode {
  return deck({ width: 1280, height: 720 }).append(
    slide({ id: "media-geometry" }).append(
      ...presetGeometryTuple.map((name, index) =>
        image({
          id: `image-geometry-${index}`,
          src: png,
          geometry: name,
          style: frame(index),
        }),
      ),
      image({
        id: "image-geometry-preset-object",
        src: png,
        geometry: { type: "preset", name: "rect" },
        style: frame(189),
      }),
      image({
        id: "image-geometry-custom",
        src: png,
        geometry: customGeometry,
        style: frame(190),
      }),
      ...presetGeometryTuple.map((name, index) =>
        video({
          id: `video-geometry-${index}`,
          src: mp4,
          geometry: name,
          style: frame(index),
        }),
      ),
      video({
        id: "video-geometry-preset-object",
        src: mp4,
        geometry: { type: "preset", name: "rect" },
        style: frame(189),
      }),
      video({
        id: "video-geometry-custom",
        src: mp4,
        geometry: customGeometry,
        style: frame(190),
      }),
      ...(["contain", "fill"] as const).map((fit, index) =>
        video({
          id: `video-fit-${fit}`,
          src: mp4,
          fit,
          style: frame(195 + index),
        }),
      ),
    ),
  );
}

function reactDocument() {
  return createElement(
    Deck,
    { width: 1280, height: 720 },
    createElement(
      Slide,
      { id: "media-geometry" },
      ...presetGeometryTuple.map((name, index) =>
        createElement(Image, {
          key: `image-${index}`,
          id: `image-geometry-${index}`,
          src: png,
          geometry: name,
          style: frame(index),
        }),
      ),
      createElement(Image, {
        id: "image-geometry-preset-object",
        src: png,
        geometry: { type: "preset", name: "rect" },
        style: frame(189),
      }),
      createElement(Image, {
        id: "image-geometry-custom",
        src: png,
        geometry: customGeometry,
        style: frame(190),
      }),
    ),
  );
}

export function buildMediaGeometryScenario(
  capability: "image" | "video",
): CapabilityScenario {
  return {
    id: `media-geometry-${capability}`,
    capability,
    description:
      "Every native preset geometry plus custom path commands on image and video objects.",
    visualCheckpoints: ["Geometry probes render without preview errors."],
    nativeCheckpoints: [
      "Every geometry remains a native preset or custom path.",
    ],
    jsx: reactDocument,
    document,
    assert({ validation }) {
      assert.equal(validation.errors.length, 0);
    },
  };
}
