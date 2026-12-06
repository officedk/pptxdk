import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { BuildError, font, resolve } from "@officedk/pptxdk";
import { box, deck, line, shape, slide, text } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

const jostFont = font("Jost*", [
  {
    weight: 400,
    data: new Uint8Array(
      readFileSync(
        new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    ),
  },
]);

const sizes = (style: Record<string, number>) => ({
  position: "absolute" as const,
  left: style["left"] ?? 0,
  top: style["top"] ?? 0,
  width: style["width"] ?? 100,
  height: style["height"] ?? 50,
});

describe("Core scope target lookup and excludedFromLayout contract", () => {
  it("excludes endpoint-mode connectors from flex layout while resolving forward and backward targets", async () => {
    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "s1" }).append(
        box({
          id: "row",
          style: {
            display: "flex",
            gap: 12,
            width: 500,
            height: 100,
            padding: 10,
          },
        }).append(
          shape({
            id: "a",
            style: sizes({ left: 0, top: 0, width: 80, height: 40 }),
          }),
          line({
            id: "conn",
            from: { id: "a", port: "right" },
            to: { id: "b", port: "left" },
            stroke: { color: "#0F172A", width: 2 },
          }),
          shape({
            id: "b",
            style: sizes({ left: 0, top: 0, width: 80, height: 40 }),
          }),
        ),
      ),
    );

    const resolution = await resolve(doc);
    const objects = resolution.report.slides[0]!.objects;
    const a = objects.find((object) => object.authorId === "a")!;
    const b = objects.find((object) => object.authorId === "b")!;
    const conn = objects.find((object) => object.authorId === "conn")!;
    const start = a.box!.x + a.box!.width;
    const end = b.box!.x;
    assert.equal(conn.box!.height, 0);
    assert.equal(conn.box!.x, Math.min(start, end));
    assert.equal(conn.box!.width, Math.abs(end - start));
  });

  it("rejects connector targets that live on another slide", async () => {
    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "s1" }).append(
        line({
          id: "to-other-slide",
          from: { id: "other-slide-shape", port: "right" },
          to: { x: 300, y: 300 },
        }),
      ),
      slide({ id: "s2" }).append(
        shape("Other", {
          id: "other-slide-shape",
          style: sizes({ left: 10, top: 10, width: 40, height: 40 }),
        }),
      ),
    );
    await assert.rejects(resolve(doc), (error: unknown) => {
      assert(error instanceof BuildError);
      return error.diagnostics.some(
        (diagnostic) => diagnostic.code === "broken-reference",
      );
    });
  });
});

describe("Core Grid definite-height auto row stretch and alignContent", () => {
  it("rejects alignContent on block containers and leaf nodes", async () => {
    for (const style of [
      { display: "block" as const, alignContent: "space-between" as const },
      { alignContent: "space-between" as const },
    ]) {
      await assert.rejects(
        resolve(
          deck({ width: 640, height: 360 }).append(
            slide({ id: "s1" }).append(
              box({ id: "b", style: { width: 100, height: 50, ...style } }),
            ),
          ),
        ),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some((diagnostic) =>
            diagnostic.message.includes("alignContent"),
          ),
      );
    }
  });

  it("stretches auto rows in definite-height grid containers", async () => {
    const resolution = await resolve(
      deck({ width: 640, height: 360 }).append(
        slide({ id: "s" }).append(
          box({
            id: "grid",
            style: {
              display: "grid",
              gridTemplateColumns: "1fr 1fr",
              width: 320,
              height: 200,
            },
          }).append(
            text("Left", {
              id: "left",
              style: { width: 100, fontFamily: jostFont },
            }),
            text("Right", {
              id: "right",
              style: { width: 100, fontFamily: jostFont },
            }),
          ),
        ),
      ),
    );
    const objects = resolution.report.slides[0]!.objects;
    const left = objects.find((object) => object.authorId === "left")!;
    const right = objects.find((object) => object.authorId === "right")!;
    assert.equal(left.box!.height, right.box!.height);
    assert.ok(left.box!.height > 0);
  });
});
