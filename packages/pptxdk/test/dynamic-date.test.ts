import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  build,
  BuildError,
  importPptx,
  preview,
  resolve,
  defineSlideLayout,
  linearGradient,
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

it("roundtrips a dynamic footer date with gradient fill and text stroke", async () => {
  const document = deck().append(
    slide({
      id: "date",
      dateTime: {
        format: "datetime11",
        style: {
          color: linearGradient(90, "#FF0000", "#0000FF"),
          textStroke: { color: "#008000", width: 2 },
        },
      },
    }),
  );
  const options = { referenceDate: new Date("2026-10-22T17:45:10Z") };
  const initial = await build(document, options);
  const imported = await importPptx(initial.pptx);
  assert.deepEqual(imported.report.diagnostics, []);
  const roundtrip = await build(imported.document, options);
  for (const result of [initial, roundtrip]) {
    const xml = strFromU8(unzipSync(result.pptx)["ppt/slides/slide1.xml"]!);
    const field = /<a:fld [^>]*type="datetime11"[^>]*>(.*?)<\/a:fld>/u.exec(
      xml,
    )?.[1];
    assert.ok(field);
    assert.match(field, /<a:ln w="19050">.*val="008000".*<\/a:ln>/u);
    assert.match(
      field,
      /<a:gradFill.*val="FF0000".*val="0000FF".*<\/a:gradFill>/u,
    );
    assert.match(field, /<a:t>17:45:10<\/a:t>/u);
  }
});

it("keeps a master date placeholder rebuildable when the footer capability is trimmed", async () => {
  const { createImporter, selectCapabilities } =
    await import("@officedk/pptxdk/build");
  const layout = defineSlideLayout({ id: "date-layout", name: "Date layout" });
  const { pptx } = await build(
    deck().append(
      slideMaster({
        id: "master",
        name: "Imported master",
        footerPlaceholders: {
          dateTime: { format: "datetime11", visible: true },
        },
      }).append(slideLayout(layout)),
      slide({ id: "date", layout }),
    ),
  );
  const capabilities = ["masters", "text"] as const;
  const importer = createImporter(await selectCapabilities(capabilities));
  const imported = await importer(pptx);
  assert.ok(
    imported.report.diagnostics.some(
      (issue) =>
        issue.code === "unsupported-mechanism" &&
        issue.mechanismHint === "text-field:datetime11" &&
        issue.location.part.startsWith("ppt/slideMasters/") &&
        issue.location.xpath?.endsWith("/a:fld"),
    ),
  );
  await buildTrimmed(imported.document, { capabilities });
});

it.each(["paragraph", "list level"])(
  "retains %s default gradient fill and stroke in text, shapes, cells, and notes",
  async (source) => {
    const style = {
      color: linearGradient(90, "#FF0000", "#0000FF"),
      textStroke: { color: "#008000" as const, width: 2 },
    };
    const fontFamily = font("Jost*", [
      {
        weight: 400,
        data: readFileSync(
          new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
        ),
      },
    ]);
    const initial = await build(
      deck().append(
        slide({ id: "date" }).append(
          text("Body", {
            style: { ...style, width: 180, height: 35, fontFamily },
          }),
          shape("Shape", {
            style: { ...style, width: 180, height: 35, fontFamily },
          }),
          table({ columns: [180], style: { fontFamily } }).append(
            row({ style: { height: 35 } }).append(cell("Cell", { style })),
          ),
          notes("Notes", { style: { ...style, fontFamily } }),
        ),
      ),
    );
    const packageEntries = unzipSync(initial.pptx);
    const expected = new Map([
      ["ppt/slides/slide1.xml", 3],
      ["ppt/notesSlides/notesSlide1.xml", 1],
    ]);
    for (const [part, count] of expected) {
      const xml = strFromU8(packageEntries[part]!);
      let moved = 0;
      packageEntries[part] = strToU8(
        xml.replaceAll(
          /(<a:lstStyle\/>)(.*?)((?:<a:p>).*?<\/a:p>)/gu,
          (
            body: string,
            listStyle: string,
            between: string,
            paragraph: string,
          ) => {
            const run = /<a:rPr([^>]*)>([^]*?<a:gradFill[^]*?)<\/a:rPr>/u.exec(
              paragraph,
            );
            if (run === null) return body;
            moved += 1;
            const def = `<a:defRPr${run[1]}>${run[2]}</a:defRPr>`;
            const withoutRunProps = paragraph.replace(run[0], "");
            if (source === "list level") {
              const gradient = /<a:gradFill.*?<\/a:gradFill>/u.exec(
                run[2]!,
              )?.[0];
              const stroke = /<a:ln.*?<\/a:ln>/u.exec(run[2]!)?.[0];
              assert.ok(gradient && stroke);
              const selectedLevel = `<a:lvl2pPr><a:defRPr>${stroke}${gradient}</a:defRPr></a:lvl2pPr>`;
              const levels = `<a:lstStyle><a:lvl1pPr><a:defRPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:lvl1pPr>${selectedLevel}</a:lstStyle>`;
              const withLevel = withoutRunProps.includes("<a:pPr")
                ? withoutRunProps.replace("<a:pPr", '<a:pPr lvl="1"')
                : withoutRunProps.replace("<a:p>", '<a:p><a:pPr lvl="1"/>');
              return levels + between + withLevel;
            }
            const prefix = listStyle + between;
            if (/<\/a:pPr>/u.test(withoutRunProps)) {
              return (
                prefix + withoutRunProps.replace("</a:pPr>", def + "</a:pPr>")
              );
            }
            if (/<a:pPr[^>]*\/>/u.test(withoutRunProps)) {
              return (
                prefix +
                withoutRunProps.replace(
                  /<a:pPr([^>]*)\/>/u,
                  `<a:pPr$1>${def}</a:pPr>`,
                )
              );
            }
            return (
              prefix +
              withoutRunProps.replace("<a:p>", `<a:p><a:pPr>${def}</a:pPr>`)
            );
          },
        ),
      );
      assert.equal(moved, count);
    }
    const imported = await importPptx(zipSync(packageEntries));
    assert.deepEqual(imported.report.diagnostics, []);
    const rebuilt = unzipSync((await build(imported.document)).pptx);
    for (const [part, count] of expected) {
      const xml = strFromU8(rebuilt[part]!);
      assert.equal([...xml.matchAll(/<a:gradFill\b/gu)].length, count);
      assert.equal(
        [...xml.matchAll(/<a:ln w="19050">.*?val="008000".*?<\/a:ln>/gu)]
          .length,
        count,
      );
    }
  },
);

it("keeps a local solid fill and stroke reset over a placeholder's inherited effects", async () => {
  const layout = defineSlideLayout({
    id: "effects-layout",
    name: "Effects layout",
    placeholders: {
      body: {
        type: "body",
        idx: 1,
        style: {
          position: "absolute",
          left: 35,
          top: 40,
          width: 250,
          height: 45,
          color: linearGradient(90, "#FF0000", "#0000FF"),
          textStroke: { color: "#008000", width: 2 },
        },
      },
    },
  });
  const { pptx } = await build(
    deck().append(
      slideMaster({ id: "master", name: "Master" }).append(slideLayout(layout)),
      slide({
        id: "text",
        layout,
        placeholders: { body: text("Local override") },
      }),
    ),
  );
  const entries = unzipSync(pptx);
  const part = "ppt/slides/slide1.xml";
  const xml = strFromU8(entries[part]!);
  const local =
    '<a:pPr><a:defRPr><a:ln><a:noFill/></a:ln><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:defRPr></a:pPr>';
  entries[part] = strToU8(xml.replace("<a:p><a:r>", `<a:p>${local}<a:r>`));
  const imported = await importPptx(zipSync(entries));
  assert.deepEqual(imported.report.diagnostics, []);
  const rebuilt = strFromU8(
    unzipSync((await build(imported.document)).pptx)[part]!,
  );
  assert.match(rebuilt, /<a:srgbClr val="ABCDEF"\/>/u);
  assert.match(rebuilt, /<a:ln><a:noFill\/><\/a:ln>/u);
  assert.doesNotMatch(rebuilt, /<a:gradFill\b/u);
});
