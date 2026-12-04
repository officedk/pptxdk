import assert from "node:assert/strict";

import {
  BuildError,
  CapabilityError,
  build,
  codegen,
  importPptx,
  preset,
  resolve,
  type PresetGeometry,
  type PresetGeometryName,
} from "@officedk/pptxdk";
import { paint } from "@officedk/pptxdk/preview";
import { deck, image, shape, slide } from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

describe("DrawingML preset adjustments", () => {
  it("allows only the guide keys for a literal name and checks runtime keys and values", () => {
    assert.deepEqual(preset("rect", undefined), {
      type: "preset",
      name: "rect",
    });
    assert.deepEqual(preset("hexagon", Object.freeze({ adj: 15_000 })).adjust, {
      adj: 15_000,
    });
    assert.deepEqual(preset("rightArrow", { adj2: 20_000 }).adjust, {
      adj2: 20_000,
    });

    // @ts-expect-error -- Rectangles have no adjustment handles, even for an empty object.
    const emptyRectangle = preset("rect", {});
    assert.deepEqual(emptyRectangle.adjust, {});
    const invalidLiteralCalls = [
      // @ts-expect-error -- The pentagon's vf guide is read-only.
      () => preset("pentagon", { vf: 105_146 }),
      // @ts-expect-error -- The hexagon's vf guide is read-only.
      () => preset("hexagon", { adj: 15_000, vf: 115_470 }),
      // @ts-expect-error -- The hexagon uses adj, with no numbered guides.
      () => preset("hexagon", { adj1: 15_000 }),
      // @ts-expect-error -- A right arrow has adj1 and adj2.
      () => preset("rightArrow", { adj3: 20_000 }),
    ];
    for (const call of invalidLiteralCalls) {
      assert.throws(call, {
        code: "invalid-geometry",
        name: CapabilityError.name,
      });
    }

    const fromSource = (
      name: PresetGeometryName,
      adjust: Readonly<Record<string, number>>,
    ) => preset(name, adjust);
    assert.deepEqual(
      fromSource("rightArrow", { adj1: -2_147_483_648, adj2: 2_147_483_647 })
        .adjust,
      {
        adj1: -2_147_483_648,
        adj2: 2_147_483_647,
      },
    );
    assert.throws(() => fromSource("rect", { adj: 0 }), {
      code: "invalid-geometry",
    });
    assert.throws(
      () =>
        fromSource(
          "rect",
          Object.defineProperty({}, "__proto__", {
            value: 0,
            enumerable: true,
          }),
        ),
      { code: "invalid-geometry" },
    );
    for (const adj of [-2_147_483_649, 2_147_483_648, 0.5, Infinity, NaN]) {
      assert.throws(() => fromSource("hexagon", { adj }), {
        code: "invalid-geometry",
      });
    }
  });

  it("rejects invalid adjustment data supplied directly to resolution", async () => {
    const invalidGeometries: PresetGeometry[] = [
      { type: "preset", name: "rect", adjust: { adj: 0 } },
      { type: "preset", name: "hexagon", adjust: { adj1: 15_000 } },
      { type: "preset", name: "star5", adjust: { hf: 105_146 } },
      { type: "preset", name: "rightArrow", adjust: { adj2: 2_147_483_648 } },
    ];
    for (const geometry of invalidGeometries) {
      const document = deck().append(
        slide({ id: "adjustments" }).append(
          shape({
            geometry,
            style: { width: 100, height: 80 },
          }),
        ),
      );
      await assert.rejects(
        resolve(document),
        (error: unknown) =>
          error instanceof BuildError &&
          error.diagnostics.some(
            ({ code, field }) =>
              code === "invalid-geometry" &&
              field?.startsWith("geometry.adjust"),
          ),
      );
    }
  });

  it("writes complete ordered guides for adjusted presets and paints with sibling defaults", async () => {
    const geometries = [
      preset("rightArrow", { adj2: 20_000 }),
      preset("hexagon", { adj: 2_147_483_647 }),
      preset("star5", { adj: 30_000 }),
      preset("pentagon"),
    ];
    const document = deck().append(
      slide({ id: "adjustments" }).append(
        ...geometries.map((geometry, index) =>
          shape({
            geometry,
            style: {
              position: "absolute",
              top: 0,
              left: index * 120,
              width: 120,
              height: 60,
              background: "#224466",
            },
          }),
        ),
      ),
    );
    const { pptx } = await build(document);
    const xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
    assert.match(
      xml,
      /<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 50000"\/><a:gd name="adj2" fmla="val 20000"\/><\/a:avLst><\/a:prstGeom>/u,
    );
    assert.match(
      xml,
      /<a:prstGeom prst="hexagon"><a:avLst><a:gd name="adj" fmla="val 2147483647"\/><a:gd name="vf" fmla="val 115470"\/><\/a:avLst><\/a:prstGeom>/u,
    );
    assert.match(
      xml,
      /<a:prstGeom prst="star5"><a:avLst><a:gd name="adj" fmla="val 30000"\/><a:gd name="hf" fmla="val 105146"\/><a:gd name="vf" fmla="val 110557"\/><\/a:avLst><\/a:prstGeom>/u,
    );
    assert.match(xml, /<a:prstGeom prst="pentagon"><a:avLst\/><\/a:prstGeom>/u);
    assert.deepEqual((await validatePptx(pptx)).errors, []);

    const { pages } = await paint(await resolve(document));
    assert.deepEqual(pages[0]?.errors, []);
    assert.match(
      pages[0]?.svg ?? "",
      /d="M0 15 L108 15 L108 0 L120 30 L108 60 L108 45 L0 45 Z"/u,
    );
    assert.match(
      pages[0]?.svg ?? "",
      /d="M120 30 L180 [^ ]+ L180 [^ ]+ L240 30 /u,
    );
  });

  it("recovers shape and picture adjustments while reporting only invalid guides", async () => {
    const src = Uint8Array.from(
      Buffer.from(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/n1sAAAAASUVORK5CYII=",
        "base64",
      ),
    );
    const style = { width: 100, height: 80 };
    const star = preset("star5", { adj: 29_000 });
    const { pptx } = await build(
      deck().append(
        slide({ id: "roundtrip" }).append(
          shape({ geometry: star, style }),
          image({ src, geometry: star, style }),
          shape({ geometry: preset("hexagon", { adj: 25_000 }), style }),
        ),
      ),
    );

    const clean = await importPptx(pptx);
    assert.deepEqual(clean.report.diagnostics, []);
    const parts = unzipSync(pptx);
    const slidePart = "ppt/slides/slide1.xml";
    const xml = strFromU8(parts[slidePart]!);
    parts[slidePart] = strToU8(
      xml.replaceAll(
        '<a:gd name="vf" fmla="val 110557"/>',
        '<a:gd name="vf" fmla="val 100000"/><a:gd name="adj4" fmla="val 123"/><a:gd name="adj" fmla="val 2147483648"/>',
      ),
    );

    const recovered = await importPptx(zipSync(parts));
    assert.deepEqual(
      recovered.report.diagnostics
        .flatMap((diagnostic) =>
          diagnostic.code === "unsupported-mechanism" &&
          diagnostic.localName === "gd" &&
          diagnostic.mechanismHint !== undefined
            ? [diagnostic.mechanismHint]
            : [],
        )
        .toSorted((left, right) => left.localeCompare(right)),
      [
        "geometry-adjust:adj4",
        "geometry-adjust:adj4",
        "geometry-adjust:vf",
        "geometry-adjust:vf",
      ],
    );
    assert.equal(
      recovered.report.diagnostics.filter(
        (diagnostic) =>
          diagnostic.code === "invalid-xml-value" &&
          diagnostic.attributeOrElement === "a:gd" &&
          diagnostic.rawValue?.includes("2147483648"),
      ).length,
      2,
    );

    for (const target of ["vanilla", "react"] as const) {
      const generated = codegen(recovered.document, { target });
      const entry = generated.files[generated.entry];
      assert.ok(typeof entry === "string");
      assert.equal(
        (entry.match(/preset\("star5", \{\s*adj: 29000,?\s*\}\)/gu) ?? [])
          .length,
        2,
      );
      assert.match(entry, /geometry[:=]["{ ]+"?hexagon/u);
    }
    const rebuilt = await build(recovered.document);
    assert.deepEqual((await validatePptx(rebuilt.pptx)).errors, []);
    const rebuiltXml = strFromU8(unzipSync(rebuilt.pptx)[slidePart]!);
    assert.match(
      rebuiltXml,
      /<a:prstGeom prst="hexagon"><a:avLst\/><\/a:prstGeom>/u,
    );
  });
});
