import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { documentCapabilities } from "@pptxdk/core";
import {
  cell,
  deck,
  defineSlideLayout,
  paragraph,
  slideLayout,
  slideMaster,
  span,
  font,
  notes,
  row,
  shape,
  slide,
  table,
  text,
} from "@pptxdk/core/document";
import { CommonNode, DeckContainer, isTheme } from "@pptxdk/core/kernel";
import {
  createCodegen,
  createImporter,
  createResolver,
  emit,
} from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

import { paint } from "../../../adapters.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

it("imports and rebuilds the list hierarchy in text boxes, shapes, table cells, and speaker notes", async () => {
  const jost = font(
    "Jost*",
    [
      {
        weight: 400,
        data: readFileSync(
          new URL(
            "../../../../assets/fonts/Jost-400-Book.ttf",
            import.meta.url,
          ),
        ),
      },
      {
        weight: 400,
        style: "italic",
        data: readFileSync(
          new URL(
            "../../../../assets/fonts/Jost-400-Italic.ttf",
            import.meta.url,
          ),
        ),
      },
      {
        weight: 700,
        data: readFileSync(
          new URL(
            "../../../../assets/fonts/Jost-700-Bold.ttf",
            import.meta.url,
          ),
        ),
      },
    ],
    { substitute: true },
  );
  const eastAsian = font("ZCOOL XiaoWei", [
    {
      weight: 400,
      data: readFileSync(
        new URL(
          "../../../../assets/fonts/ZCOOLXiaoWei_400Regular.ttf",
          import.meta.url,
        ),
      ),
    },
  ]);
  const source = deck({
    width: 640,
    height: 360,
    theme: { fonts: { major: jost, minor: jost, majorEastAsian: eastAsian } },
  }).append(
    slide({ id: "slide" }).append(
      text("TextSeed", {
        style: {
          position: "absolute",
          left: 10,
          top: 10,
          width: 200,
          height: 140,
          fontFamily: jost,
        },
      }),
      table({
        columns: [200],
        style: { position: "absolute", left: 240, top: 10, width: 200 },
      }).append(row({ style: { height: 140 } }).append(cell("CellSeed"))),
      shape("ShapeSeed", {
        name: "List Shape",
        geometry: "ellipse",
        style: {
          position: "absolute",
          left: 10,
          top: 180,
          width: 200,
          height: 140,
          fontFamily: jost,
          border: { width: 2, color: "#123456" },
        },
      }),
      notes("NotesSeed"),
    ),
  );
  const resolve = createResolver(documentCapabilities);
  const importPptx = createImporter(documentCapabilities);
  const parts = unzipSync((await emit(await resolve(source))).pptx);
  const list = `<a:lstStyle>
    <a:defPPr algn="r"><a:lnSpc><a:spcPct val="130000"/></a:lnSpc><a:buChar char="•"/><a:defRPr sz="1600" lang="en-US"><a:latin typeface="+mn-lt"/><a:ea typeface="+mj-ea"/></a:defRPr></a:defPPr>
    <a:lvl1pPr marL="190500" indent="-95250" rtl="0" fontAlgn="base" eaLnBrk="1" latinLnBrk="1" hangingPunct="0"><a:spcAft><a:spcPct val="18750"/></a:spcAft><a:defRPr i="1" spc="75" cap="all" u="sng">
      <a:ln w="9525"><a:solidFill><a:srgbClr val="443322"/></a:solidFill></a:ln>
      <a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="112233"/></a:gs><a:gs pos="100000"><a:srgbClr val="445566"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>
      <a:effectLst><a:outerShdw blurRad="9525" dist="19050" dir="5400000"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>
    </a:defRPr></a:lvl1pPr>
    <a:lvl9pPr algn="ctr"><a:buAutoNum type="arabicPeriod" startAt="3"/><a:defRPr sz="2400" i="1"/></a:lvl9pPr>
  </a:lstStyle>`;
  const paragraphs = `<a:p><a:r><a:t>First</a:t></a:r></a:p>
    <a:p><a:pPr lvl="8" algn="l"><a:buNone/><a:defRPr i="0"/></a:pPr><a:r><a:rPr sz="1800"><a:solidFill><a:srgbClr val="1177AA"/></a:solidFill></a:rPr><a:t>Second paragraph wraps across several independent words 汉字</a:t></a:r></a:p>
    <a:p><a:pPr lvl="8"/><a:endParaRPr b="1" i="0" lang="fr-FR"/></a:p>`;
  for (const [part, tag, marker] of [
    ["ppt/slides/slide1.xml", "p", "TextSeed"],
    ["ppt/slides/slide1.xml", "a", "CellSeed"],
    ["ppt/slides/slide1.xml", "p", "ShapeSeed"],
    ["ppt/notesSlides/notesSlide1.xml", "p", "NotesSeed"],
  ] as const) {
    const original = strFromU8(parts[part]!);
    let replaced = false;
    parts[part] = strToU8(
      original.replace(
        new RegExp(`<${tag}:txBody>[\\s\\S]*?</${tag}:txBody>`, "gu"),
        (body) => {
          if (!body.includes(marker)) return body;
          replaced = true;
          return body.replace(
            /<a:lstStyle\/>[\s\S]*?(?=<\/[ap]:txBody>)/u,
            `${list}${paragraphs}`,
          );
        },
      ),
    );
    assert.ok(replaced, marker);
  }
  const result = await importPptx(zipSync(parts));
  assert.ok(result.document instanceof DeckContainer);
  const slideNode = result.document.children.find(
    (node) => node instanceof CommonNode && node.type === "slide",
  );
  assert.ok(slideNode instanceof CommonNode);
  const textNode = slideNode.children.find(
    (node) => node instanceof CommonNode && node.type === "text",
  );
  const shapeNode = slideNode.children.find(
    (node) => node instanceof CommonNode && node.type === "shape",
  );
  assert.ok(shapeNode instanceof CommonNode);
  assert.equal(shapeNode.props["geometry"], "ellipse");
  assert.deepEqual(
    JSON.parse(
      JSON.stringify(
        (shapeNode.props["style"] as Record<string, unknown>)["border"],
      ),
    ),
    { width: 2, color: "#123456" },
  );
  const notesNode = slideNode.children.find(
    (node) => node instanceof CommonNode && node.type === "notes",
  );
  const tableNode = slideNode.children.find(
    (node) => node instanceof CommonNode && node.type === "table",
  );
  assert.ok(tableNode instanceof CommonNode);
  const rowNode = tableNode.children[0];
  assert.ok(rowNode instanceof CommonNode);
  const cellNode = rowNode.children[0];
  assert.ok(
    textNode instanceof CommonNode &&
      notesNode instanceof CommonNode &&
      cellNode instanceof CommonNode,
  );
  for (const host of [textNode, shapeNode, cellNode, notesNode]) {
    const [first, second, empty] = host.children;
    assert.ok(
      first instanceof CommonNode &&
        second instanceof CommonNode &&
        empty instanceof CommonNode,
    );
    assert.deepEqual(JSON.parse(JSON.stringify(first.props["style"])), {
      align: "right",
      lineHeight: "130%",
      spacingAfter: 4,
      marginLeft: 20,
      indent: -10,
      list: { type: "bullet", character: "•" },
      fontFamily: "minor",
      eastAsianFontFamily: "major",
      fontSize: "16pt",
      fontStyle: "italic",
      letterSpacing: 1,
      textTransform: "uppercase",
      textDecoration: "underline",
      color: {
        type: "linear-gradient",
        angle: 90,
        stops: [
          { color: "#112233", position: 0 },
          { color: "#445566", position: 1 },
        ],
      },
      textStroke: { width: 1, color: "#443322" },
      textShadow: { blur: 1, distance: 2, angle: 90, color: "#000000" },
      lang: "en-US",
    });
    assert.match(JSON.stringify(second.props), /"align":"left"/u);
    assert.match(JSON.stringify(second.props), /"fontSize":"24pt"/u);
    assert.match(JSON.stringify(second.props), /"fontStyle":"normal"/u);
    assert.equal(
      (second.props["style"] as Record<string, unknown>)["list"],
      undefined,
    );
    const run = second.children[0];
    assert.ok(run instanceof CommonNode);
    assert.deepEqual(
      { ...(run.props["style"] as object) },
      { fontSize: "18pt", color: "#1177AA" },
    );
    assert.match(JSON.stringify(empty.props), /"fontWeight":"bold"/u);
    assert.match(JSON.stringify(empty.props), /"lang":"fr-FR"/u);
    assert.match(JSON.stringify(empty.props), /"fontStyle":"normal"/u);
    assert.deepEqual(
      JSON.parse(
        JSON.stringify(
          (empty.props["style"] as Record<string, unknown>)["list"],
        ),
      ),
      {
        type: "number",
        style: "arabicPeriod",
        level: 8,
        startAt: 3,
      },
    );
  }
  assert.equal(
    result.report.diagnostics.some(
      ({ code }) =>
        code === "unconsumed-xml" || code === "compatibility-fallback",
    ),
    false,
  );
  assert.equal(
    result.report.diagnostics.some(
      (diagnostic) =>
        diagnostic.location.xpath?.includes("lstStyle") &&
        diagnostic.location.xpath.includes("/@"),
    ),
    false,
  );
  for (const master of result.document.masters) {
    if (isTheme(master.theme))
      master.theme.set({
        fonts: { major: jost, minor: jost, majorEastAsian: eastAsian },
      });
  }
  const resolution = await resolve(result.document);
  const preview = await paint(resolution);
  assert.deepEqual(preview.pages[0]?.errors, []);
  const svg = preview.pages[0]?.svg;
  assert.ok(svg);
  const glyphs = [
    ...svg.matchAll(
      /fill="#1177AA"[^>]*transform="translate\(([\d.-]+) ([\d.-]+)/gu,
    ),
  ];
  for (const belongsToHost of [
    (x: number, y: number) => x < 220 && y < 180,
    (x: number, y: number) => x < 220 && y >= 180,
    (x: number) => x >= 240,
  ]) {
    const baselines = new Set(
      glyphs
        .filter((match) => belongsToHost(Number(match[1]), Number(match[2])))
        .map((match) => match[2]),
    );
    assert.ok(
      baselines.size >= 2,
      "Inherited font metrics must wrap the line in each drawable host",
    );
  }
  assert.deepEqual(
    (await validatePptx((await emit(resolution)).pptx)).errors,
    [],
  );

  const codegen = createCodegen(documentCapabilities);
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "drawing-list-styles",
      originLabel: "roundtrip-imported",
      result: codegen(result.document, { target }),
      assertRebuilt: (_validated, rebuilt) => {
        const rebuiltParts = unzipSync(rebuilt);
        const slideXml = strFromU8(rebuiltParts["ppt/slides/slide1.xml"]!);
        const notesXml = strFromU8(
          rebuiltParts["ppt/notesSlides/notesSlide1.xml"]!,
        );
        const listIndent = /marL="190500" indent="-95250"/gu;
        assert.equal([...slideXml.matchAll(listIndent)].length, 3);
        const rebuiltShape = [
          ...slideXml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/gu),
        ].find(([node]) => node.includes("List Shape"))?.[0];
        assert.ok(rebuiltShape);
        assert.match(rebuiltShape, /<a:prstGeom prst="ellipse"/u);
        assert.match(
          rebuiltShape,
          /<a:ln w="19050"[^>]*>.*?<a:srgbClr val="123456"/u,
        );
        assert.match(
          rebuiltShape,
          /Second paragraph wraps across several independent words 汉字/u,
        );
        assert.equal([...notesXml.matchAll(listIndent)].length, 1);
      },
    })),
    ["drawing-list-styles"],
    "roundtrip-imported",
  );
  assert.equal(batch.relocatedRebuildCount, 2);

  const slidePart = "ppt/slides/slide1.xml";
  parts[slidePart] = strToU8(
    strFromU8(parts[slidePart]!).replace(/<p:sp>[\s\S]*?<\/p:sp>/gu, (node) =>
      node.includes("List Shape")
        ? node
            .replace('sz="1600"', 'sz="garbage"')
            .replace('val="18750"', 'val="99999999"')
            .replace('rtl="0"', 'rtl="1"')
            .replace('fontAlgn="base"', 'fontAlgn="bogus"')
            .replace('eaLnBrk="1"', 'eaLnBrk="0"')
            .replace('latinLnBrk="1"', 'latinLnBrk="bogus"')
            .replace(
              'hangingPunct="0"',
              'hangingPunct="bogus" defTabSz="bogus"',
            )
            .replace("</a:effectLst>", '<a:softEdge rad="9525"/></a:effectLst>')
            .replace(
              '<a:buChar char="•"/>',
              '<a:buChar char="•"/><a:tabLst><a:tab pos="285750"/></a:tabLst>',
            )
        : node,
    ),
  );
  const invalid = await importPptx(zipSync(parts));
  assert.ok(
    invalid.report.diagnostics.some(
      (item) =>
        item.code === "invalid-xml-value" &&
        item.attributeOrElement === "a:spcPct/@val" &&
        item.rawValue === "99999999" &&
        item.location.objectName === "List Shape" &&
        item.location.xpath?.endsWith("/a:lvl1pPr/a:spcAft/a:spcPct"),
    ),
  );
  for (const attribute of ["rtl", "eaLnBrk"]) {
    assert.ok(
      invalid.report.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "unsupported-mechanism" &&
          diagnostic.localName === attribute &&
          diagnostic.location.part === slidePart &&
          diagnostic.location.xpath?.endsWith(
            `/a:lstStyle/a:lvl1pPr/@${attribute}`,
          ),
      ),
      attribute,
    );
  }
  for (const attribute of [
    "fontAlgn",
    "latinLnBrk",
    "hangingPunct",
    "defTabSz",
  ]) {
    assert.ok(
      invalid.report.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "invalid-xml-value" &&
          diagnostic.attributeOrElement === `@${attribute}` &&
          diagnostic.rawValue === "bogus" &&
          diagnostic.location.part === slidePart &&
          diagnostic.location.xpath?.endsWith(
            `/a:lstStyle/a:lvl1pPr/@${attribute}`,
          ),
      ),
      attribute,
    );
  }
  assert.ok(
    invalid.report.diagnostics.some(
      (diagnostic) =>
        diagnostic.code === "invalid-xml-value" &&
        diagnostic.attributeOrElement === "@sz" &&
        diagnostic.location.xpath?.includes("lstStyle"),
    ),
  );
  assert.ok(
    invalid.report.diagnostics.some(
      (diagnostic) =>
        diagnostic.code === "unsupported-mechanism" &&
        diagnostic.localName === "tabLst" &&
        diagnostic.location.xpath?.includes("lstStyle"),
    ),
  );
  assert.ok(
    invalid.report.diagnostics.some(
      (diagnostic) =>
        diagnostic.code === "unsupported-mechanism" &&
        diagnostic.localName === "softEdge" &&
        diagnostic.location.xpath?.includes("lstStyle"),
    ),
  );
});

it("retains an empty shape paragraph with a list-level text decoration", async () => {
  const resolve = createResolver(documentCapabilities);
  const source = deck().append(
    slide({ id: "empty" }).append(
      shape("Seed", { style: { width: 120, height: 60 } }),
    ),
  );
  const parts = unzipSync((await emit(await resolve(source))).pptx);
  const part = "ppt/slides/slide1.xml";
  parts[part] = strToU8(
    strFromU8(parts[part]!).replace(
      /<p:txBody>[\s\S]*?<\/p:txBody>/u,
      '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr u="sng"/></a:lvl1pPr></a:lstStyle><a:p/></p:txBody>',
    ),
  );
  const imported = await createImporter(documentCapabilities)(zipSync(parts));
  assert.deepEqual(imported.report.diagnostics, []);
  const rebuilt = await emit(await resolve(imported.document));
  assert.match(
    strFromU8(unzipSync(rebuilt.pptx)[part]!),
    /<p:txBody>[\s\S]*? u="sng"/u,
  );
});

it("promotes a single paragraph only when its host can express the effective style", async () => {
  const style = { width: 120, height: 60 };
  const source = deck().append(
    slide({ id: "single" }).append(
      text("PlainText", { style }),
      shape("PlainShape", { style }),
      text("IndentedText", { style }),
      shape("IndentedShape", { style }),
      table({ columns: [120, 120, 120] }).append(
        row({ style: { height: 60 } }).append(
          cell("PlainCell"),
          cell("SpacedCell"),
          cell("EmptyCell"),
        ),
      ),
      notes("NotesSeed"),
    ),
  );
  const parts = unzipSync(
    (await emit(await createResolver(documentCapabilities)(source))).pptx,
  );
  const plain =
    '<a:p><a:pPr algn="r"><a:defRPr sz="2000"><a:effectLst><a:outerShdw dist="9525"/></a:effectLst></a:defRPr></a:pPr><a:r><a:rPr lang="fr-FR"><a:effectLst/></a:rPr><a:t>Single</a:t></a:r></a:p>';
  const indented = plain.replace(
    'algn="r"',
    'algn="r" marL="190500" indent="-95250"',
  );
  const spaced = plain.replace(
    "<a:defRPr",
    '<a:spcAft><a:spcPts val="600"/></a:spcAft><a:defRPr',
  );
  const empty = '<a:p><a:endParaRPr sz="1800" lang="es-ES"/></a:p>';
  const paragraphsByMarker = {
    PlainText: plain,
    PlainShape: plain,
    PlainCell: plain,
    NotesSeed: plain,
    IndentedText: indented,
    IndentedShape: indented,
    SpacedCell: spaced,
    EmptyCell: empty,
  };
  for (const part of [
    "ppt/slides/slide1.xml",
    "ppt/notesSlides/notesSlide1.xml",
  ]) {
    parts[part] = strToU8(
      strFromU8(parts[part]!).replace(
        /<([pa]):txBody>[\s\S]*?<\/\1:txBody>/gu,
        (body, tag: string) => {
          const entry = Object.entries(paragraphsByMarker).find(([marker]) =>
            body.includes(`>${marker}</a:t>`),
          );
          if (entry === undefined) return body;
          const [, paragraph] = entry;
          return `<${tag}:txBody><a:bodyPr tIns="95250" anchor="ctr" wrap="none"/><a:lstStyle/>${paragraph}</${tag}:txBody>`;
        },
      ),
    );
  }
  const imported = await createImporter(documentCapabilities)(zipSync(parts));
  const page = imported.document.children.find(
    (node) => node instanceof CommonNode && node.type === "slide",
  );
  assert.ok(page instanceof CommonNode);
  const [plainText, plainShape, indentedText, indentedShape, tableNode, note] =
    page.children;
  assert.ok(tableNode instanceof CommonNode && note instanceof CommonNode);
  const rowNode = tableNode.children[0];
  assert.ok(rowNode instanceof CommonNode);
  const [plainCell, spacedCell, emptyCell] = rowNode.children;
  for (const node of [plainText, plainShape, plainCell]) {
    assert.ok(node instanceof CommonNode);
    assert.deepEqual(node.children, [{ type: "#text", text: "Single" }]);
    assert.equal(
      (node.props["style"] as Record<string, unknown>)["textShadow"],
      "none",
    );
    assert.equal(
      (node.props["style"] as Record<string, unknown>)["fontSize"],
      "20pt",
    );
    assert.equal(
      (node.props["style"] as Record<string, unknown>)["lang"],
      "fr-FR",
    );
  }
  for (const node of [plainText, plainShape, indentedText, indentedShape]) {
    assert.ok(node instanceof CommonNode);
    const style = node.props["style"] as Record<string, unknown>;
    assert.equal(style["paddingTop"], 10);
    assert.equal(style["verticalAlign"], "middle");
    assert.equal(style["textWrap"], "nowrap");
    assert.equal(style["marginLeft"], undefined);
  }
  for (const node of [indentedText, indentedShape, spacedCell, note]) {
    assert.ok(node instanceof CommonNode);
    const paragraph = node.children[0];
    assert.ok(
      paragraph instanceof CommonNode && paragraph.type === "paragraph",
    );
    const style = paragraph.props["style"] as Record<string, unknown>;
    assert.equal(style["fontSize"], "20pt");
    assert.equal(style["align"], "right");
    if (node === spacedCell) assert.equal(style["spacingAfter"], 8);
    if (node === indentedShape || node === indentedText) {
      assert.equal(style["marginLeft"], 20);
      assert.equal(style["indent"], -10);
    }
  }
  assert.ok(emptyCell instanceof CommonNode);
  assert.equal(
    (emptyCell.props["style"] as Record<string, unknown>)["fontSize"],
    "18pt",
  );
  assert.equal(
    (emptyCell.props["style"] as Record<string, unknown>)["lang"],
    "es-ES",
  );

  const generate = createCodegen(documentCapabilities);
  const rebuilt = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "single-rich-paragraph",
      originLabel: "roundtrip-imported",
      result: generate(imported.document, { target }),
      assertRebuilt: (_validated, pptx) => {
        const xml = strFromU8(unzipSync(pptx)["ppt/slides/slide1.xml"]!);
        assert.equal(
          [...xml.matchAll(/marL="190500" indent="-95250"/gu)].length,
          2,
        );
        assert.match(xml, /<a:spcAft><a:spcPts val="600"\/><\/a:spcAft>/u);
      },
    })),
    ["single-rich-paragraph"],
    "roundtrip-imported",
  );
  assert.equal(rebuilt.relocatedRebuildCount, 2);
});

const decorationFont = font(
  "Jost*",
  [
    {
      weight: 400,
      data: readFileSync(
        new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
      ),
    },
  ],
  { substitute: true },
);
it("cascades underline and strike independently before projecting each run", async () => {
  const source = deck({
    theme: { fonts: { major: decorationFont, minor: decorationFont } },
  }).append(
    slide({ id: "decorations" }).append(
      text("Seed", { style: { width: 240, height: 120 } }),
    ),
  );
  const resolve = createResolver(documentCapabilities);
  const importPptx = createImporter(documentCapabilities);
  const parts = unzipSync((await emit(await resolve(source))).pptx);
  const part = "ppt/slides/slide1.xml";
  parts[part] = strToU8(
    strFromU8(parts[part]!).replace(
      /<a:lstStyle\/>[\s\S]*?(?=<\/p:txBody>)/u,
      `<a:lstStyle><a:defPPr><a:defRPr u="sng"/></a:defPPr><a:lvl1pPr><a:defRPr strike="sngStrike"/></a:lvl1pPr></a:lstStyle>
    <a:p><a:r><a:t>Both</a:t></a:r><a:r><a:rPr u="none"/><a:t>Strike</a:t></a:r></a:p>
    <a:p><a:pPr><a:defRPr strike="noStrike"/></a:pPr><a:r><a:t>Underline</a:t></a:r><a:r><a:rPr u="none"/><a:t>Plain</a:t></a:r></a:p>`,
    ),
  );
  const imported = await importPptx(zipSync(parts));
  assert.ok(imported.document instanceof DeckContainer);
  for (const master of imported.document.masters) {
    if (isTheme(master.theme))
      master.theme.set({
        fonts: { major: decorationFont, minor: decorationFont },
      });
  }
  const resolution = await resolve(imported.document);
  const preview = await paint(resolution);
  assert.deepEqual(preview.pages[0]!.errors, []);
  // Three decorated text segments on the page, two at distinct heights on the first line.
  const strokes = [
    ...preview.pages[0]!.svg!.matchAll(
      /<rect x="[^"]+" y="([^"]+)"[^>]*fill="#000000"/gu,
    ),
  ];
  assert.equal(strokes.length, 3);
  assert.ok(Number(strokes[1]![1]) < Number(strokes[0]![1]));
  const verifyRuns = (pptx: Uint8Array) => {
    const xml = strFromU8(unzipSync(pptx)[part]!);
    const runAttrs = [
      ...xml.matchAll(/<a:r><a:rPr ([^>]+)>[\s\S]*?<a:t[^>]*>([^<]+)<\/a:t>/gu),
    ];
    assert.deepEqual(
      runAttrs.map(([, attrs, word]) => [
        word,
        /u="sng"/u.test(attrs!),
        /strike="sngStrike"/u.test(attrs!),
      ]),
      [
        ["Both", true, false],
        ["Strike", false, true],
        ["Underline", true, false],
        ["Plain", false, false],
      ],
    );
    assert.match(runAttrs[3]![1]!, /u="none"/u);
    assert.match(runAttrs[3]![1]!, /strike="noStrike"/u);
  };
  const rebuilt = (await emit(resolution)).pptx;
  verifyRuns(rebuilt);
  const reimported = await importPptx(rebuilt);
  verifyRuns((await emit(await resolve(reimported.document))).pptx);
  const codegen = createCodegen(documentCapabilities);
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "drawing-run-decoration",
      originLabel: "roundtrip-imported",
      result: codegen(imported.document, { target }),
      assertRebuilt: (_validated, pptx) => verifyRuns(pptx),
    })),
    ["drawing-run-decoration"],
    "roundtrip-imported",
  );
  assert.equal(batch.relocatedRebuildCount, 2);
  assert.deepEqual(
    imported.report.diagnostics
      .filter((d) => d.code === "compatibility-fallback")
      .map((d) => [d.location.part, d.location.xpath?.split("/").at(-1)]),
    [[part, "a:r[1]"]],
  );
});

it("keeps an inherited decoration distinct from an explicit clear across master, layout and slide placeholders", async () => {
  const layout = defineSlideLayout({
    name: "Decorated",
    placeholders: {
      title: {
        type: "title",
        style: { left: 10, top: 10, width: 360, height: 120 },
        listStyles: { 1: { lang: "en-US" } },
      },
    },
  });
  const document = deck({
    theme: { fonts: { major: decorationFont, minor: decorationFont } },
  }).append(
    slideMaster({
      id: "master",
      textStyles: { titleStyle: { 1: { textDecoration: "underline" } } },
      placeholders: {
        title: { type: "title", listStyles: { 1: { fontSize: 18 } } },
      },
    }).append(slideLayout(layout)),
    slide({
      id: "page",
      layout,
      placeholders: {
        title: [
          paragraph([
            span("Inherited", { style: { color: "#135724" } }),
            span("Clear", {
              style: { textDecoration: "none", color: "#246813" },
            }),
          ]),
        ],
      },
    }),
  );
  const resolve = createResolver(documentCapabilities);
  const importPptx = createImporter(documentCapabilities);
  const authored = await resolve(document);
  const preview = await paint(authored);
  assert.deepEqual(preview.pages[0]!.errors, []);
  assert.match(preview.pages[0]!.svg!, /<rect [^>]*fill="#135724"/u);
  assert.doesNotMatch(preview.pages[0]!.svg!, /<rect [^>]*fill="#246813"/u);
  const parts = unzipSync((await emit(authored)).pptx);
  const slidePart = "ppt/slides/slide1.xml";
  const masterPart = "ppt/slideMasters/slideMaster1.xml";
  const layoutPart = "ppt/slideLayouts/slideLayout1.xml";
  assert.match(
    strFromU8(parts[slidePart]!),
    /<a:rPr[^>]*u="none"[^>]*strike="noStrike"/u,
  );
  // Keep the master underline, add an independent strike on its placeholder,
  // then clear just the underline on the layout and just the strike on the slide.
  parts[masterPart] = strToU8(
    strFromU8(parts[masterPart]!).replace(
      /<a:defRPr sz="/u,
      '<a:defRPr strike="sngStrike" sz="',
    ),
  );
  parts[layoutPart] = strToU8(
    strFromU8(parts[layoutPart]!).replace(
      /<a:defRPr lang="en-US"/u,
      '<a:defRPr u="none" lang="en-US"',
    ),
  );
  parts[slidePart] = strToU8(
    strFromU8(parts[slidePart]!).replace(
      'u="none" strike="noStrike"',
      'strike="noStrike"',
    ),
  );
  const imported = await importPptx(zipSync(parts));
  assert.ok(imported.document instanceof DeckContainer);
  for (const master of imported.document.masters)
    if (isTheme(master.theme))
      master.theme.set({
        fonts: { major: decorationFont, minor: decorationFont },
      });
  const resolution = await resolve(imported.document);
  const projected = await paint(resolution);
  assert.deepEqual(projected.pages[0]!.errors, []);
  const decorationY = /<rect [^>]* y="([\d.-]+)" [^>]*fill="#135724"/u;
  assert.ok(
    Number(decorationY.exec(projected.pages[0]!.svg!)?.[1]) <
      Number(decorationY.exec(preview.pages[0]!.svg!)?.[1]),
  );
  assert.doesNotMatch(projected.pages[0]!.svg!, /<rect [^>]*fill="#246813"/u);
  const verifyFiles = (pptx: Uint8Array) => {
    const files = unzipSync(pptx);
    assert.match(
      strFromU8(files[layoutPart]!),
      /<a:defRPr[^>]*strike="sngStrike"/u,
    );
    const slideXml = strFromU8(files[slidePart]!);
    const [inherited, cleared] = [...slideXml.matchAll(/<a:r><a:rPr([^>]*)/gu)];
    assert.ok(inherited && cleared);
    assert.doesNotMatch(inherited[1]!, /(?:u|strike)="/u);
    assert.match(cleared[1]!, /u="none" strike="noStrike"/u);
  };
  const rebuilt = (await emit(resolution)).pptx;
  verifyFiles(rebuilt);
  const reimported = await importPptx(rebuilt);
  verifyFiles((await emit(await resolve(reimported.document))).pptx);
  const codegen = createCodegen(documentCapabilities);
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "placeholder-decoration",
      originLabel: "roundtrip-imported",
      result: codegen(imported.document, { target }),
      assertRebuilt: (_validated, pptx) => verifyFiles(pptx),
    })),
    ["placeholder-decoration"],
    "roundtrip-imported",
  );
  assert.equal(batch.relocatedRebuildCount, 2);
});

it("honors list removal on a master placeholder when materializing an orphan", async () => {
  const layout = defineSlideLayout({ name: "Blank", placeholders: {} });
  const source = deck().append(
    slideMaster({
      id: "master",
      textStyles: {
        bodyStyle: { 1: { list: { type: "bullet", character: "*" } } },
      },
      placeholders: {
        body: {
          type: "body",
          idx: 7,
          listStyles: { 1: { marginLeft: 20, indent: -10 } },
        },
      },
    }).append(slideLayout(layout)),
    slide({ id: "s", layout }),
  );
  const resolve = createResolver(documentCapabilities);
  const parts = unzipSync((await emit(await resolve(source))).pptx);
  const part = "ppt/slides/slide1.xml";
  const master = "ppt/slideMasters/slideMaster1.xml";
  const original = strFromU8(parts[master]!);
  const orphan =
    '<p:sp><p:nvSpPr><p:cNvPr id="44" name="Orphan"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="99"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2857500" cy="476250"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Orphan</a:t></a:r></a:p></p:txBody></p:sp>';
  parts[part] = strToU8(
    strFromU8(parts[part]!).replace("</p:spTree>", orphan + "</p:spTree>"),
  );
  for (const clear of [false, true]) {
    const xml = clear
      ? original.replace(
          /(<a:lstStyle><a:lvl1pPr[^>]*?)\/>/u,
          "$1><a:buNone/></a:lvl1pPr>",
        )
      : original;
    const imported = await createImporter(documentCapabilities)(
      zipSync({ ...parts, [master]: strToU8(xml) }),
    );
    const rebuilt = strFromU8(
      unzipSync((await emit(await resolve(imported.document))).pptx)[part]!,
    );
    assert.match(rebuilt, /marL="190500" indent="-95250"/u);
    assert.equal(rebuilt.includes('<a:buChar char="*"/>'), !clear);
  }
});

it("keeps orphan placeholder paragraph indents editable independently of the text box", async () => {
  const layout = defineSlideLayout({ name: "Blank", placeholders: {} });
  const seed = deck({
    theme: { fonts: { major: decorationFont, minor: decorationFont } },
  }).append(
    slideMaster({
      id: "master",
      textStyles: {
        bodyStyle: {
          2: {
            marginLeft: 8,
            indent: -4,
            list: { type: "bullet" },
            fontSize: "18pt",
            color: "#245678",
          },
        },
      },
    }).append(slideLayout(layout)),
    slide({ id: "page", layout }),
  );
  const resolve = createResolver(documentCapabilities);
  const importPptx = createImporter(documentCapabilities);
  const parts = unzipSync((await emit(await resolve(seed))).pptx);
  const part = "ppt/slides/slide1.xml";
  const bodies = [
    [
      "Local",
      '<a:lvl2pPr marL="285750" indent="-142875"/>',
      '<a:pPr lvl="1" marL="190500" indent="-95250"><a:buNone/></a:pPr>',
    ],
    [
      "ListStyle",
      '<a:lvl2pPr marL="285750" indent="-142875"><a:buNone/></a:lvl2pPr>',
      '<a:pPr lvl="1"/>',
    ],
    ["Plain", "", ""],
  ];
  const shapes = bodies.map(
    ([name, levels, pPr], index) => `<p:sp>
    <p:nvSpPr><p:cNvPr id="${100 + index}" name="${name}"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="${100 + index}"/></p:nvPr></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="381000" y="${(index + 1) * 571500}"/><a:ext cx="2857500" cy="476250"/></a:xfrm></p:spPr>
    <p:txBody><a:bodyPr lIns="0"/><a:lstStyle>${levels}</a:lstStyle><a:p>${pPr}<a:r><a:t>${name}</a:t></a:r></a:p></p:txBody>
  </p:sp>`,
  );
  parts[part] = strToU8(
    strFromU8(parts[part]!).replace(
      "</p:spTree>",
      shapes.join("") + "</p:spTree>",
    ),
  );
  const imported = await importPptx(zipSync(parts));
  assert.deepEqual(
    imported.report.diagnostics
      .filter((d) => d.location.part === part)
      .map((d) => [
        d.code,
        d.location.objectName,
        d.code === "compatibility-fallback" && d.loss,
      ]),
    ["Local", "ListStyle", "Plain"].map((name) => [
      "compatibility-fallback",
      name,
      { lost: "master-layout-inheritance", retainedAs: "text" },
    ]),
  );

  const checkText = (doc: CommonNode, localIndent: number) => {
    const page = doc.children.find(
      (child) => child instanceof CommonNode && child.kind === "slide",
    );
    assert.ok(page instanceof CommonNode);
    const [local, fromList, plain] = page.children;
    assert.ok(
      local instanceof CommonNode &&
        fromList instanceof CommonNode &&
        plain instanceof CommonNode,
    );
    for (const [index, node] of [local, fromList, plain].entries()) {
      assert.equal(node.kind, "text");
      assert.equal(node.props["placeholder"], undefined);
      const style = node.props["style"] as Record<string, unknown>;
      assert.deepEqual(
        [style["left"], style["top"], style["width"], style["height"]],
        [40, (index + 1) * 60, 300, 50],
      );
      assert.equal(style["marginLeft"], undefined);
      assert.equal(style["indent"], undefined);
    }
    assert.deepEqual(plain.children, [{ type: "#text", text: "Plain" }]);
    for (const [node, margin, indent] of [
      [local, 20, localIndent],
      [fromList, 30, -15],
    ] as const) {
      const p = node.children[0];
      assert.ok(p instanceof CommonNode && p.kind === "paragraph");
      const style = p.props["style"] as Record<string, unknown>;
      assert.deepEqual(
        [style["marginLeft"], style["indent"], style["list"]],
        [margin, indent, undefined],
      );
    }
    const paragraphNode = local.children[0];
    assert.ok(paragraphNode instanceof CommonNode);
    return paragraphNode;
  };
  const localParagraph = checkText(imported.document, -10);
  const style = localParagraph.props["style"] as Record<string, unknown>;
  assert.deepEqual([style["fontSize"], style["color"]], ["18pt", "#245678"]);
  assert.ok(imported.document instanceof DeckContainer);
  for (const master of imported.document.masters)
    if (isTheme(master.theme))
      master.theme.set({
        fonts: { major: decorationFont, minor: decorationFont },
      });

  for (const [indent, expectedX] of [
    [-10, 50],
    [5, 65],
  ] as const) {
    if (indent === 5) localParagraph.style({ indent });
    const resolution = await resolve(imported.document);
    const preview = await paint(resolution);
    assert.deepEqual(preview.pages[0]!.errors, []);
    const glyph = /fill="#245678"[^>]*transform="translate\(([\d.-]+) /u.exec(
      preview.pages[0]!.svg!,
    );
    assert.ok(glyph);
    assert.equal(Number(glyph[1]), expectedX);
    const pptx = (await emit(resolution)).pptx;
    checkText((await importPptx(pptx)).document, indent);
  }
  const codegen = createCodegen(documentCapabilities);
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId: "orphan-placeholder-indent",
      originLabel: "roundtrip-imported",
      result: codegen(imported.document, { target }),
      assertRebuilt: async (_validated, pptx) => {
        checkText((await importPptx(pptx)).document, 5);
      },
    })),
    ["orphan-placeholder-indent"],
    "roundtrip-imported",
  );
  assert.equal(batch.relocatedRebuildCount, 2);
});
