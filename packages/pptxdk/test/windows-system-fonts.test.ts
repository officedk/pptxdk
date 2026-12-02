import assert from "node:assert/strict";
import { existsSync } from "node:fs";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import { create } from "fontkit";
import { it } from "vitest";

import { queryWindowsFonts } from "../src/system-fonts/windows.ts";
import { stripVariableFontTables } from "./acceptance/sfnt-test-helpers.ts";

const path = fileURLToPath(
  new URL("./assets/fonts/AxisSample-ital.ttf", import.meta.url),
);

it("selects an unnamed intermediate italic weight from a DirectWrite family candidate", async () => {
  const discover = async (family: string) => {
    assert.equal(family, "Axis Sample");
    return [{ Path: path, Index: 0, Win32Family: true }];
  };
  assert.deepEqual(
    await queryWindowsFonts(
      { family: "Axis  Sample", weight: 575, style: "italic" },
      undefined,
      discover,
    ),
    [await readFile(path)],
  );
  assert.deepEqual(
    await queryWindowsFonts(
      { family: "Axis Sample", weight: 999, style: "italic" },
      undefined,
      discover,
    ),
    [],
  );
});

it("prefers static faces across DirectWrite family models and keeps ties within the preferred model", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptxdk-directwrite-"));
  try {
    const regular = Buffer.from(stripVariableFontTables(await readFile(path)));
    const other = Buffer.concat([regular, Buffer.alloc(4)]);
    const regularPath = join(directory, "regular.ttf");
    const otherPath = join(directory, "another.ttf");
    await writeFile(regularPath, regular);
    await writeFile(otherPath, other);
    const variable = { Path: path, Index: 0, Win32Family: true };
    const typographic = { Path: regularPath, Index: 0, Win32Family: false };
    const win32 = { Path: otherPath, Index: 0, Win32Family: true };
    const requested = {
      family: "Axis Sample",
      weight: 400,
      style: "normal",
    } as const;
    for (const [candidates, expected] of [
      [[variable, typographic], [regular]],
      [[typographic, variable, win32], [other]],
      [
        [win32, variable, { ...typographic, Win32Family: true }],
        [other, regular],
      ],
    ] as const) {
      const matches = await queryWindowsFonts(
        requested,
        undefined,
        async () => [...candidates],
      );
      assert.deepEqual(matches, expected);
    }
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

const segoe = join(process.env.SystemRoot ?? "", "Fonts", "SegUIVar.ttf");
it.skipIf(process.platform !== "win32" || !existsSync(segoe))(
  "discovers the installed Segoe UI Variable file through native DirectWrite at an intermediate weight",
  async () => {
    const bytes = await readFile(segoe);
    const face = create(bytes);
    assert("variationAxes" in face && face.variationAxes.wght);
    const matches = await queryWindowsFonts({
      family: face.familyName,
      weight: 537,
      style: "normal",
    });
    assert.ok(matches.some((match) => bytes.equals(match)));
  },
);
