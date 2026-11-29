import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  build,
  BuildError,
  importPptx,
  preview,
  resolve,
  defineSlideLayout,
} from "@officedk/pptxdk";
import {
  build as buildTrimmed,
  resolve as resolveTrimmed,
} from "@officedk/pptxdk/build";
import {
  cell,
  dateTime,
  deck,
  font,
  notes,
  row,
  shape,
  table,
  paragraph,
  slide,
  slideLayout,
  slideMaster,
  slideNumber,
  text,
} from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

it("rejects invalid reference dates at the resolve, build, and preview entries", async () => {
  const document = deck({ width: 320, height: 180 }).append(
    slide({ id: "date" }),
  );
  for (const run of [resolve, build, preview]) {
    await assert.rejects(
      run(document, { referenceDate: "2026-02-30" }),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (diagnostic) =>
            diagnostic.code === "invalid-options" &&
            diagnostic.field === "referenceDate",
        ),
    );
  }
});

it("caches all fourteen inline field types in UTC and uses the effective text language", async () => {
  const formats = [
    "datetimeFigureOut",
    "datetime1",
    "datetime2",
    "datetime3",
    "datetime4",
    "datetime5",
    "datetime6",
    "datetime7",
    "datetime8",
    "datetime9",
    "datetime10",
    "datetime11",
    "datetime12",
    "datetime13",
  ] as const;
  const page = slide({ id: "fields" });
  page.append(
    text(
      formats.map((format) => paragraph(dateTime({ format }))),
      { id: "english", style: { width: 350, height: 170 } },
    ),
    text(dateTime({ format: "datetime2" }), {
      id: "french",
      style: { lang: "fr-CA", width: 350, height: 30 },
    }),
  );
  const document = deck({ width: 400, height: 200 }).append(page);
  const referenceDate = "2007-10-13T01:28:34+09:00";
  const capabilities = ["text", "slide-background"] as const;
  const resolution = await resolve(document, { referenceDate });
  assert.deepEqual(
    resolution.slide("fields").get("english").text?.split("\n"),
    [
      "10/12/2007",
      "10/12/2007",
      "Friday, October 12, 2007",
      "12 October 2007",
      "October 12, 2007",
      "12-Oct-07",
      "October 07",
      "Oct-07",
      "10/12/2007 4:28 PM",
      "10/12/2007 4:28:34 PM",
      "16:28",
      "16:28:34",
      "4:28 PM",
      "4:28:34 PM",
    ],
  );
  assert.equal(
    resolution.slide("fields").get("french").text,
    "vendredi 12 octobre 2007",
  );
  const trimmed = await resolveTrimmed(document, {
    capabilities,
    referenceDate,
  });
  assert.equal(
    trimmed.slide("fields").get("english").text,
    resolution.slide("fields").get("english").text,
  );
  const { pptx } = await buildTrimmed(document, {
    capabilities,
    referenceDate,
  });
  const artifact = await validatePptx(pptx);
  assert.deepEqual(artifact.errors, []);
  assert.deepEqual(
    artifact.slides[0]?.objects[0]?.text?.paragraphs.map(
      (paragraph) => paragraph.runs[0]?.field,
    ),
    formats,
  );
  assert.equal(
    artifact.slides[0]?.objects[1]?.text?.text,
    "vendredi 12 octobre 2007",
  );
});

it("inherits one date footer content mode and uses the fixed UTC instant by default", async () => {
  const master = slideMaster({
    id: "calendar",
    footerPlaceholders: { dateTime: { format: "datetime11" } },
  });
  const layout = defineSlideLayout({
    id: "edition",
    footerPlaceholders: { dateTime: { text: "First edition" } },
  });
  master.append(slideLayout(layout));
  const document = deck({ width: 400, height: 200 }).append(
    master,
    slide({ id: "static", layout, dateTime: true }),
    slide({ id: "override", layout, dateTime: { format: "datetime12" } }),
  );
  const solution = await resolve(document);
  const defaults = await resolve(
    deck({ width: 400, height: 200 }).append(
      slide({ id: "default", dateTime: true }),
    ),
  );
  assert.equal(
    defaults.slide("default").footer?.dateTime?.format,
    "datetimeFigureOut",
  );
  assert.equal(defaults.slide("default").footer?.dateTime?.text, "01/02/2026");
  assert.equal(solution.slide("static").footer?.dateTime?.format, undefined);
  assert.equal(
    solution.slide("static").footer?.dateTime?.text,
    "First edition",
  );
  assert.equal(
    solution.slide("override").footer?.dateTime?.format,
    "datetime12",
  );
  assert.equal(solution.slide("override").footer?.dateTime?.text, "9:04 AM");
});

it("rejects conflicting fixed text and format on slide, master, and layout date slots", async () => {
  const conflict = { text: "Fixed date", format: "datetime1" } as const;
  const documents = [
    // @ts-expect-error -- The public slot declaration type also rejects the conflict.
    deck().append(slide({ id: "date", dateTime: conflict })),
    deck().append(
      slideMaster({
        id: "master",
        // @ts-expect-error -- The public slot declaration type also rejects the conflict.
        footerPlaceholders: { dateTime: conflict },
      }).append(slideLayout({ id: "layout" })),
      slide({ id: "date" }),
    ),
    deck().append(
      slideMaster({ id: "master" }).append(
        slideLayout({
          id: "layout",
          // @ts-expect-error -- The public slot declaration type also rejects the conflict.
          footerPlaceholders: { dateTime: conflict },
        }),
      ),
      slide({ id: "date" }),
    ),
  ];
  for (const document of documents) {
    await assert.rejects(
      build(document),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics.some(
          (diagnostic) =>
            diagnostic.message.includes("dateTime") ||
            ("field" in diagnostic && diagnostic.field?.includes("dateTime")),
        ),
    );
  }
});

it("isolates an unrecognized native field while roundtripping the neighboring date and page number", async () => {
  const document = deck().append(
    slide({ id: "date" }).append(
      text(
        [
          dateTime({ format: "datetime11" }),
          dateTime({ format: "datetime12" }),
          slideNumber(),
        ],
        {
          name: "Date stamp",
          style: { width: 220, height: 30 },
        },
      ),
    ),
  );
  const built = await build(document);
  const parts = unzipSync(built.pptx);
  const name = "ppt/slides/slide1.xml";
  parts[name] = strToU8(
    strFromU8(parts[name]!).replace(
      'type="datetime12"',
      'type="unknown-field"',
    ),
  );
  const archive = zipSync(parts);
  const invalid = await validatePptx(archive);
  assert.ok(
    invalid.errors.some((error) => error.code === "invalid-text-field"),
  );
  const imported = await importPptx(archive);
  assert.ok(
    imported.report.diagnostics.some(
      (diagnostic) =>
        diagnostic.code === "unsupported-mechanism" &&
        diagnostic.mechanismHint === "text-field:unknown-field",
    ),
  );
  const rebuilt = await build(imported.document);
  const valid = await validatePptx(rebuilt.pptx);
  assert.deepEqual(valid.errors, []);
  assert.deepEqual(
    valid.slides[0]?.objects[0]?.text?.paragraphs[0]?.runs.map(
      (run) => run.field,
    ),
    ["datetime11", "slidenum"],
  );
});

it("uses one UTC reference for native shape, cell, and speaker notes fields", async () => {
  const fontFamily = font("Jost*", [
    {
      weight: 400,
      data: readFileSync(
        new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    },
  ]);
  const document = deck({ width: 320, height: 180 }).append(
    slide({ id: "date" }).append(
      shape(dateTime({ format: "datetime10" }), {
        style: { width: 140, height: 30, fontFamily },
      }),
      table({ columns: [120], style: { fontFamily } }).append(
        row({ style: { height: 35 } }).append(
          cell(dateTime({ format: "datetime11" })),
        ),
      ),
      notes(dateTime({ format: "datetime13" }), { style: { fontFamily } }),
    ),
  );
  const options = {
    referenceDate: new Date("2026-10-22T17:45:10Z"),
    embedFonts: "full",
  } as const;
  const initial = await build(document, options);
  const imported = await importPptx(initial.pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const roundtrip = await build(imported.document, options);
  for (const result of [initial, roundtrip]) {
    const parts = unzipSync(result.pptx);
    const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!);
    const notesPart = Object.keys(parts).find((name) =>
      /^ppt\/notesSlides\/notesSlide\d+\.xml$/u.test(name),
    );
    assert.ok(notesPart);
    const notesXml = strFromU8(parts[notesPart]!);
    assert.match(slideXml, /type="datetime10"[^]*?<a:t>17:45<\/a:t>/u);
    assert.match(slideXml, /type="datetime11"[^]*?<a:t>17:45:10<\/a:t>/u);
    assert.match(notesXml, /type="datetime13"[^]*?<a:t>5:45:10 PM<\/a:t>/u);
  }
});
