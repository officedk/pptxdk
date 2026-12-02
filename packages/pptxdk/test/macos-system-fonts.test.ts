import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import { create } from "fontkit";
import { it } from "vitest";

import { queryMacSystemFonts } from "../src/system-fonts/macos.ts";
import { buildTestTtc } from "./acceptance/sfnt-test-helpers.ts";

it("reads the installed Core Text descriptor's face from a collection", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptxdk-core-text-"));
  try {
    const regular = await readFile(
      new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
    );
    const bold = await readFile(
      new URL("./assets/fonts/Jost-700-Bold.ttf", import.meta.url),
    );
    const path = join(directory, "installed faces.ttc");
    await writeFile(path, buildTestTtc([regular, bold]));
    const matches = await queryMacSystemFonts(
      { family: "Jost*", weight: 700, style: "normal" },
      undefined,
      async () => [{ path, postscriptName: "Jost-Bold" }],
    );
    assert.equal(matches.length, 1);
    const selected = create(Buffer.from(matches[0]!));
    assert("postscriptName" in selected);
    assert.equal(selected.postscriptName, "Jost-Bold");
    // The collection also contains the requested regular face, but it was not discovered.
    assert.deepEqual(
      await queryMacSystemFonts(
        { family: "Jost*", weight: 400, style: "normal" },
        undefined,
        async () => [{ path, postscriptName: "Jost-Bold" }],
      ),
      [],
    );
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

it("excludes approximate and unsupported Core Text candidates", async () => {
  const path = fileURLToPath(
    new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
  );
  const regular = async () => [{ path, postscriptName: "Jost-Book" }];
  for (const requested of [
    { family: "Other", weight: 400, style: "normal" },
    { family: "Jost*", weight: 500, style: "normal" },
    { family: "Jost*", weight: 400, style: "italic" },
  ] as const) {
    assert.deepEqual(
      await queryMacSystemFonts(requested, undefined, regular),
      [],
    );
  }
  const unsupported = fileURLToPath(
    new URL("./assets/fonts/Jost-OFL.txt", import.meta.url),
  );
  assert.deepEqual(
    await queryMacSystemFonts(
      { family: "Noto Naskh Arabic", weight: 400, style: "normal" },
      undefined,
      async () => [{ path: unsupported, postscriptName: "Unknown" }],
    ),
    [],
  );
});

it("matches a Core Text instance by the collection member's family and axes", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptxdk-core-text-"));
  try {
    const regular = await readFile(
      new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
    );
    const variable = await readFile(
      new URL("./assets/fonts/AxisSample-ital.ttf", import.meta.url),
    );
    const path = join(directory, "installed faces.ttc");
    await writeFile(path, buildTestTtc([regular, variable]));
    const discover = async () => [
      { path, postscriptName: "AxisSample-BoldItalic" },
    ];
    const matches = await queryMacSystemFonts(
      { family: "Axis Sample", weight: 575, style: "italic" },
      undefined,
      discover,
    );
    assert.equal(matches.length, 1);
    const face = create(Buffer.from(matches[0]!));
    assert("variationAxes" in face);
    assert.equal(face.familyName, "Axis Sample");
    assert.ok(face.variationAxes.ital);
    for (const requested of [
      { family: "Jost*", weight: 400, style: "normal" },
      { family: "Axis Sample", weight: 999, style: "italic" },
    ] as const) {
      assert.deepEqual(
        await queryMacSystemFonts(requested, undefined, discover),
        [],
      );
    }
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});
