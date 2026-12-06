import assert from "node:assert/strict";

import { type CommonNode, type Geometry } from "@officedk/pptxdk";
import { deck, image, slide, video } from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import { presetGeometryTuple } from "../../../helpers/preset-geometries.ts";
import type { CapabilityScenario } from "../../acceptance-runner.ts";
import { Deck, Image, Slide, Video } from "../../adapters.ts";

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
    left: 4 + (index % 20) * 60,
    top: 4 + Math.floor(index / 20) * 32,
    width: 48,
    height: 24,
  };
}

type MediaProbe = {
  readonly id: string;
  readonly geometry?: Geometry | undefined;
  readonly fit?: "cover" | "contain" | "fill" | undefined;
  readonly style: ReturnType<typeof frame>;
};

function buildProbes(capability: "image" | "video"): readonly MediaProbe[] {
  const prefix = capability === "image" ? "image" : "video";
  const probes: MediaProbe[] = [
    ...presetGeometryTuple.map((name, index) => ({
      id: `${prefix}-geometry-${index}`,
      geometry: name,
      style: frame(index),
    })),
    {
      id: `${prefix}-geometry-preset-object`,
      geometry: { type: "preset", name: "rect" },
      style: frame(189),
    },
    {
      id: `${prefix}-geometry-custom`,
      geometry: customGeometry,
      style: frame(190),
    },
  ];
  if (capability === "video") {
    for (const [index, fit] of (
      ["contain", "fill", "cover"] as const
    ).entries()) {
      probes.push({
        id: `video-fit-${fit}`,
        fit,
        style: frame(192 + index),
      });
    }
  }
  return probes;
}

export function buildMediaGeometryScenario(
  capability: "image" | "video",
): CapabilityScenario {
  const probes = buildProbes(capability);
  return {
    id: `media-geometry-${capability}`,
    capability,
    description: `Every native preset geometry plus custom path commands on ${capability} objects.`,
    visualCheckpoints: ["Geometry probes render without preview errors."],
    nativeCheckpoints: [
      "Every geometry remains a native preset or custom path.",
    ],
    jsx() {
      return createElement(
        Deck,
        { width: 1280, height: 720 },
        createElement(
          Slide,
          { id: `media-geometry-${capability}` },
          ...probes.map((probe) =>
            capability === "image"
              ? createElement(Image, {
                  key: probe.id,
                  id: probe.id,
                  src: png,
                  geometry: probe.geometry,
                  style: probe.style,
                })
              : createElement(Video, {
                  key: probe.id,
                  id: probe.id,
                  src: mp4,
                  geometry: probe.geometry,
                  fit: probe.fit,
                  style: probe.style,
                }),
          ),
        ),
      );
    },
    document(): CommonNode {
      return deck({ width: 1280, height: 720 }).append(
        slide({ id: `media-geometry-${capability}` }).append(
          ...probes.map((probe) =>
            capability === "image"
              ? image({
                  id: probe.id,
                  src: png,
                  geometry: probe.geometry,
                  style: probe.style,
                })
              : video({
                  id: probe.id,
                  src: mp4,
                  geometry: probe.geometry,
                  fit: probe.fit,
                  style: probe.style,
                }),
          ),
        ),
      );
    },
    assert({ validation, preview }) {
      assert.equal(validation.errors.length, 0);
      assert.equal(preview.pages.length, 1);
      assert.deepEqual(preview.pages[0]?.errors, []);
      const objects = validation.slides[0]?.objects ?? [];
      assert.equal(objects.length, probes.length);
      const expectedKind = capability === "image" ? "image" : "video";
      assert.equal(
        objects.every((obj) => obj.kind === expectedKind),
        true,
      );
      assert.equal(
        objects.some((obj) => obj.geometry === "custom"),
        true,
      );
      assert.equal(
        objects.some((obj) => obj.geometry === "star5"),
        true,
      );
    },
  };
}
