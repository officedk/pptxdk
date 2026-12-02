import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { documentCapabilities } from "@pptxdk/core";
import {
  chart,
  deck,
  defineSlideLayout,
  font,
  slide,
  slideLayout,
  slideMaster,
  type ChartProps,
} from "@pptxdk/core/document";
import { BuildError, defaultColorMap } from "@pptxdk/core/kernel";
import {
  CodegenError,
  createCodegen,
  createImporter,
  createResolver,
  emit,
} from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

import {
  Chart,
  Deck,
  Slide,
  SlideLayout,
  SlideMaster,
  expandDocument,
  paint,
} from "../../../adapters.ts";
import { verifyBatchGeneratedSourcesAndRelocatedRebuilds } from "../../../codegen-batch-acceptance.ts";

const resolve = createResolver(documentCapabilities);
const importPptx = createImporter(documentCapabilities);
const codegen = createCodegen(documentCapabilities);
const chartPath = "ppt/charts/chart1.xml";
const mapping = {
  ...defaultColorMap,
  accent1: "accent2",
  accent2: "accent3",
  accent3: "accent4",
} as const;

const pie: ChartProps = {
  plotArea: { layout: { left: 10, top: 10, width: 160, height: 160 } },
  style: { position: "absolute", top: 20, width: 180, height: 180 },
  groups: [
    {
      kind: "pie",
      data: { kind: "shared-categories", categories: ["A", "B", "C"] },
      series: [
        {
          name: "Market",
          values: [1, 1, 1],
          points: {
            2: {
              color: {
                color: { slot: "accent3", lumMod: 0.5, lumOff: 0.25 },
                alpha: 0.5,
              },
            },
          },
        },
      ],
    },
  ],
};
const mapped: ChartProps = {
  ...pie,
  colorMapOverride: mapping,
  style: { ...pie.style, left: 20 },
};
const unmapped: ChartProps = { ...pie, style: { ...pie.style, left: 220 } };
function vanillaDeck(left: ChartProps = mapped) {
  return deck({ width: 420, height: 220 }).append(
    slide({ id: "colors" }).append(chart(left), chart(unmapped)),
  );
}

async function pieColors(document: Parameters<typeof resolve>[0]) {
  const preview = await paint(await resolve(document));
  assert.deepEqual(preview.pages[0]?.errors, []);
  const svg = preview.pages[0]?.svg ?? "";
  return Array.from(
    svg.matchAll(/<path[^>]* fill="([^"]+)" fill-opacity="([^"]+)"/gu),
    ([, color, opacity]) => [color, opacity],
  );
}

const expectedColors = [
  ["#C0504D", "1"],
  ["#9BBB59", "1"],
  ["#7E62A1", "0.5"],
  ["#4F81BD", "1"],
  ["#C0504D", "1"],
  ["#97B852", "0.5"],
];

it("applies a chart color map to explicit and automatic slice colors without changing its neighbor", async () => {
  const vanilla = vanillaDeck();
  const react = await expandDocument(
    <Deck width={420} height={220}>
      <Slide id="colors">
        <Chart {...mapped} />
        <Chart {...unmapped} />
      </Slide>
    </Deck>,
  );

  for (const document of [vanilla, react]) {
    assert.deepEqual(await pieColors(document), expectedColors);
    const { pptx } = await emit(await resolve(document));
    const parts = unzipSync(pptx);
    const left = strFromU8(parts[chartPath]!);
    const right = strFromU8(parts["ppt/charts/chart2.xml"]!);
    assert.match(
      left,
      /<c:roundedCorners[^>]*\/><c:clrMapOvr\b[^>]*accent1="accent2"[^>]*\/><c:chart>/u,
    );
    assert.doesNotMatch(right, /<c:clrMapOvr\b/u);
    assert.match(
      left,
      /<a:schemeClr val="accent3"><a:lumMod val="50000"\/><a:lumOff val="25000"\/><a:alpha val="50000"\/><\/a:schemeClr>/u,
    );
    const validation = await validatePptx(pptx);
    assert.deepEqual(validation.errors, []);
    assert.deepEqual(
      validation.slides[0]?.objects.map(({ chart }) => chart?.colorMapOverride),
      [mapping, undefined],
    );
  }
});

it("keeps a chart editable when its chartSpace color override is invalid", async () => {
  const { pptx } = await emit(await resolve(vanillaDeck()));
  const parts = unzipSync(pptx);
  const chartXml = strFromU8(parts[chartPath]!);
  for (const [replacement, slot] of [
    ["", "accent1"],
    [' accent1="invalid"', "accent1"],
    [' accent1="accent2" extra="accent3"', "extra"],
  ] as const) {
    parts[chartPath] = strToU8(
      chartXml.replace(' accent1="accent2"', replacement),
    );
    const invalid = zipSync(parts);
    const imported = await importPptx(invalid);
    const chartDiagnostics = imported.report.diagnostics.filter(
      ({ location }) => location.part === chartPath,
    );
    assert.deepEqual(
      chartDiagnostics.map(({ code, disposition, location }) => [
        code,
        disposition,
        location.xpath,
      ]),
      [
        [
          "invalid-xml-value",
          "recovered",
          `/c:chartSpace/c:clrMapOvr/@${slot}`,
        ],
      ],
    );
    assert.deepEqual(await pieColors(imported.document), [
      ...expectedColors.slice(3),
      ...expectedColors.slice(3),
    ]);
    const validation = await validatePptx(invalid);
    assert.ok(
      validation.errors.some(
        ({ code, part }) =>
          code === "invalid-chart-color-map" && part === chartPath,
      ),
    );
  }
});

it("preserves a chart color map through import and both strictly compiled source rebuilds", async () => {
  const { pptx } = await emit(await resolve(vanillaDeck()));
  const imported = await importPptx(pptx);
  assert.deepEqual(
    imported.report.diagnostics.filter(
      ({ location }) => location.part === chartPath,
    ),
    [],
  );
  assert.deepEqual(await pieColors(imported.document), expectedColors);

  const scenarioId = "chart-color-map";
  const targets = ["vanilla", "react"] as const;
  const rebuiltPackages: Uint8Array[] = [];
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    targets.map((target) => ({
      scenarioId,
      originLabel: "roundtrip-imported" as const,
      result: codegen(imported.document, { target }),
      assertRebuilt(_validation, rebuilt) {
        const xml = strFromU8(unzipSync(rebuilt)[chartPath]!);
        assert.match(xml, /<c:clrMapOvr\b[^>]*accent1="accent2"/u);
        rebuiltPackages.push(rebuilt);
      },
    })),
    [scenarioId],
    "roundtrip-imported",
  );
  assert.equal(batch.typecheckedCaseCount, 2);
  assert.equal(batch.relocatedRebuildCount, 2);
  for (const rebuilt of rebuiltPackages) {
    assert.deepEqual(
      await pieColors((await importPptx(rebuilt)).document),
      expectedColors,
    );
  }
});

it("rejects incomplete maps, invalid slots, and the master shorthand before resolving or printing charts", async () => {
  const { accent1: _accent1, ...incomplete } = mapping;
  for (const badMap of [
    incomplete,
    { ...mapping, accent1: "bg1" },
    { ...mapping, extra: "accent1" },
    "master",
  ]) {
    const malformed = vanillaDeck({
      ...mapped,
      colorMapOverride: badMap as typeof mapping,
    });
    await assert.rejects(
      () => resolve(malformed),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "invalid-prop",
    );
    for (const target of ["vanilla", "react"] as const) {
      assert.throws(
        () => codegen(malformed, { target }),
        (error) =>
          error instanceof CodegenError &&
          error.diagnostics[0]?.code === "unexpressible-value" &&
          error.diagnostics[0].field?.split(".")[0] === "colorMapOverride",
      );
    }
  }
});

it("cycles default series colors through the chart map or the inherited page map", async () => {
  const column: ChartProps = {
    style: pie.style,
    axes: {
      category: { kind: "category", visible: false },
      value: { kind: "value", visible: false },
    },
    groups: [
      {
        kind: "column",
        axes: { category: "category", value: "value" },
        data: { kind: "shared-categories", categories: ["Q1"] },
        series: [
          { name: "Actual", values: [6] },
          { name: "Target", values: [4] },
        ],
      },
    ],
  };
  const document = deck({ width: 420, height: 220 }).append(
    slide({
      id: "series-colors",
      colorMapOverride: { ...defaultColorMap, accent1: "accent6" },
    }).append(
      chart({ ...column, style: mapped.style, colorMapOverride: mapping }),
      chart({ ...column, style: unmapped.style }),
    ),
  );
  const preview = await paint(await resolve(document));
  assert.deepEqual(preview.pages[0]?.errors, []);
  const svg = preview.pages[0]?.svg ?? "";
  assert.deepEqual(
    Array.from(
      svg.matchAll(/<rect[^>]* fill="(#[A-F0-9]+)" fill-opacity="1"/gu),
      ([, color]) => color,
    ),
    ["#C0504D", "#9BBB59", "#F79646", "#C0504D"],
  );
});

it("keeps a chart theme local to its chart and preserves its independent package relationship", async () => {
  const local = {
    ...mapped,
    themeOverride: {
      colors: { accent2: "#102030", accent3: "#506070" },
      formatScheme: {
        name: "Chart Format",
        fillStyles: [{ kind: "solid", color: { color: "#456789" } }],
      },
    },
  } as const satisfies ChartProps;
  const layout = defineSlideLayout({
    id: "brand-layout",
    name: "Brand Layout",
    type: "blank",
    themeOverride: { colors: { accent6: "#8899AA" } },
  });
  const empty = {
    ...unmapped,
    themeOverride: { colors: { accent1: undefined }, fonts: {} },
  };
  const pageOverride = {
    colors: { accent1: "#224466", accent5: "#AABBCC" },
  } as const;
  const expected = [
    ["#102030", "1"],
    ["#506070", "1"],
    expectedColors[2],
    ["#224466", "1"],
    ...expectedColors.slice(4),
  ];
  const react = await expandDocument(
    <Deck width={420} height={220}>
      <SlideMaster id="brand" name="Brand">
        <SlideLayout layout={layout} />
      </SlideMaster>
      <Slide id="colors" layout={layout} themeOverride={pageOverride}>
        <Chart {...local} />
        <Chart {...empty} />
      </Slide>
    </Deck>,
  );
  const vanilla = deck({ width: 420, height: 220 }).append(
    slideMaster({ id: "brand", name: "Brand" }).append(slideLayout(layout)),
    slide({
      id: "colors",
      layout,
      themeOverride: pageOverride,
    }).append(chart(local), chart(empty)),
  );
  for (const document of [vanilla, react]) {
    assert.deepEqual(await pieColors(document), expected);
    const { pptx } = await emit(await resolve(document));
    const parts = unzipSync(pptx);
    const rels = strFromU8(parts["ppt/charts/_rels/chart1.xml.rels"]!);
    const target =
      /\/themeOverride" Target="\.\.\/(theme\/themeOverride\d+\.xml)"/u.exec(
        rels,
      )?.[1];
    assert.ok(target);
    assert.match(
      rels,
      /\/package" Target="\.\.\/embeddings\/Microsoft_Excel_Worksheet1\.xlsx"/u,
    );
    const overrideXml = strFromU8(parts[`ppt/${target}`]!);
    assert.match(overrideXml, /<a:accent5><a:srgbClr val="AABBCC"\/>/u);
    assert.match(overrideXml, /<a:accent6><a:srgbClr val="8899AA"\/>/u);
    assert.match(
      overrideXml,
      /<a:fmtScheme name="Chart Format"><a:fillStyleLst><a:solidFill><a:srgbClr val="456789"\/>/u,
    );
    assert.deepEqual(
      Object.keys(parts)
        .filter((path) => path.startsWith("ppt/theme/themeOverride"))
        .sort(),
      [
        "ppt/theme/themeOverride1.xml",
        "ppt/theme/themeOverride2.xml",
        "ppt/theme/themeOverride3.xml",
      ],
    );
    assert.doesNotMatch(
      strFromU8(parts["ppt/charts/_rels/chart2.xml.rels"]!),
      /\/themeOverride"/u,
    );
    const valid = await validatePptx(pptx);
    assert.deepEqual(valid.errors, []);
    assert.equal(
      valid.slides[0]?.objects[0]?.chart?.themeOverridePart,
      `ppt/${target}`,
    );
    assert.equal(
      valid.slides[0]?.objects[0]?.chart?.embeddedWorkbook?.part,
      "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx",
    );
    const imported = await importPptx(pptx);
    assert.deepEqual(await pieColors(imported.document), expected);
    const rebuiltParts = unzipSync(
      (await emit(await resolve(imported.document))).pptx,
    );
    assert.match(
      strFromU8(rebuiltParts[`ppt/${target}`]!),
      /<a:fmtScheme name="Chart Format">/u,
    );
  }
});

it("preserves a chart-local scheme color with a luminance offset alone", async () => {
  const { pptx } = await emit(
    await resolve(
      vanillaDeck({
        ...mapped,
        themeOverride: { colors: { accent4: "#404040" } },
      }),
    ),
  );
  const parts = unzipSync(pptx);
  const xml = strFromU8(parts[chartPath]!);
  const combined = '<a:lumMod val="50000"/><a:lumOff val="25000"/>';
  assert.ok(xml.includes(combined));
  const offset = '<a:lumOff val="20000"/>';
  parts[chartPath] = strToU8(xml.replace(combined, offset));
  const original = zipSync(parts);
  assert.deepEqual((await validatePptx(original)).errors, []);
  const imported = await importPptx(original);
  assert.deepEqual(imported.report.diagnostics, []);
  assert.deepEqual((await pieColors(imported.document))[2], ["#737373", "0.5"]);
  const { pptx: rebuilt } = await emit(await resolve(imported.document));
  assert.deepEqual((await validatePptx(rebuilt)).errors, []);
  assert.match(
    strFromU8(unzipSync(rebuilt)[chartPath]!),
    /<a:schemeClr val="accent3"><a:lumMod val="100000"\/><a:lumOff val="20000"\/><a:alpha val="50000"\/><\/a:schemeClr>/u,
  );
});

it("embeds fonts from chart theme slots and restores their native weights after import", async () => {
  const semiBold = font("Darker Grotesque SemiBold", [
    {
      weight: 600,
      data: new Uint8Array(
        readFileSync(
          new URL(
            "../../../../assets/fonts/DarkerGrotesque-SemiBold.ttf",
            import.meta.url,
          ),
        ),
      ),
    },
  ]);
  const jost = font("Jost*", [
    {
      weight: 400,
      data: new Uint8Array(
        readFileSync(
          new URL(
            "../../../../assets/fonts/Jost-400-Book.ttf",
            import.meta.url,
          ),
        ),
      ),
    },
  ]);
  const cjk = font("ZCOOL XiaoWei", [
    {
      weight: 400,
      data: new Uint8Array(
        readFileSync(
          new URL(
            "../../../../assets/fonts/ZCOOLXiaoWei_400Regular.ttf",
            import.meta.url,
          ),
        ),
      ),
    },
  ]);
  const themed = {
    style: { ...mapped.style, width: 320, height: 220 },
    title: {
      text: "Market",
      style: { fontFamily: "major", fontWeight: 600, color: "accent4" },
    },
    legend: {
      position: "right",
      style: { eastAsianFontFamily: "major", color: "accent6" },
    },
    axes: {
      category: {
        kind: "category",
        title: {
          text: "类别",
          style: { eastAsianFontFamily: "major", color: "accent5" },
        },
      },
      value: { kind: "value", style: { fontFamily: "minor" } },
    },
    groups: [
      {
        kind: "column",
        axes: { category: "category", value: "value" },
        data: { kind: "shared-categories", categories: ["中文"] },
        dataLabels: {
          value: true,
          style: { eastAsianFontFamily: "minor", color: "accent3" },
        },
        series: [
          {
            name: "市场",
            values: [1],
            dataLabels: {
              style: { fontFamily: "major", fontWeight: 600 },
            },
          },
          {
            name: "本季",
            values: [2],
            points: {
              0: {
                dataLabels: {
                  style: { fontFamily: "major", fontWeight: 600 },
                },
              },
            },
          },
        ],
      },
    ],
    colorMapOverride: mapping,
    themeOverride: {
      colors: { accent4: "#335577", accent5: "#447799", accent6: "#5588AA" },
      fonts: {
        major: semiBold,
        minor: jost,
        majorEastAsian: cjk,
        minorEastAsian: cjk,
      },
    },
  } as const satisfies ChartProps;
  const authorVanilla = (props: ChartProps) =>
    deck({ width: 420, height: 280 }).append(
      slide({ id: "fonts" }).append(chart(props)),
    );
  const authoredReact = await expandDocument(
    <Deck width={420} height={280}>
      <Slide id="fonts">
        <Chart {...themed} />
      </Slide>
    </Deck>,
  );
  const resolved = await resolve(authorVanilla(themed));
  assert.deepEqual(
    (await resolve(authoredReact)).report.fonts,
    resolved.report.fonts,
  );
  assert.deepEqual(
    resolved.report.fonts
      .filter(({ hasResource }) => hasResource)
      .sort((left, right) => left.family.localeCompare(right.family))
      .map(({ family, weight }) => [family, weight]),
    [
      ["Darker Grotesque SemiBold", 600],
      ["Jost*", 400],
      ["ZCOOL XiaoWei", 400],
    ],
  );
  const preview = await paint(resolved);
  assert.deepEqual(preview.pages[0]?.errors, []);
  for (const color of ["335577", "447799", "5588AA"]) {
    assert.ok(preview.pages[0]?.svg?.includes(`fill="#${color}"`));
  }
  const unavailableFont = await resolve(
    authorVanilla({
      ...themed,
      title: { ...themed.title, text: "𠮷" },
    }),
  );
  await assert.rejects(
    emit(unavailableFont, { embedFonts: "full" }),
    (error) =>
      error instanceof BuildError &&
      error.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "font-unavailable" &&
          diagnostic.reason === "missing-resource",
      ),
  );
  const { pptx } = await emit(resolved, { embedFonts: "full" });
  const valid = await validatePptx(pptx);
  assert.deepEqual(valid.errors, []);
  const imported = await importPptx(pptx);
  const rebuilt = await resolve(imported.document);
  assert.ok(
    rebuilt.report.fonts.some(
      ({ family, weight, hasResource }) =>
        family === "Darker Grotesque SemiBold" && weight === 600 && hasResource,
    ),
  );
  const reemitted = await emit(rebuilt, { embedFonts: "full" });
  assert.deepEqual((await validatePptx(reemitted.pptx)).errors, []);

  const scenarioId = "chart-theme-fonts";
  const batch = await verifyBatchGeneratedSourcesAndRelocatedRebuilds(
    (["vanilla", "react"] as const).map((target) => ({
      scenarioId,
      originLabel: "roundtrip-imported" as const,
      result: codegen(imported.document, { target }),
      assertRebuilt(validation) {
        assert.equal(
          validation.slides[0]?.objects[0]?.chart?.themeOverride?.fonts.major,
          "Darker Grotesque SemiBold",
        );
      },
    })),
    [scenarioId],
    "roundtrip-imported",
  );
  assert.equal(batch.typecheckedCaseCount, 2);
  assert.equal(batch.relocatedRebuildCount, 2);
}, 60_000);

it("recovers package theme overrides and locates broken relationships on layouts, slides, and charts", async () => {
  const layout = defineSlideLayout({
    id: "layout",
    themeOverride: { colors: { accent1: "#224466" } },
  });
  const document = deck({ width: 420, height: 220 }).append(
    slideMaster({ id: "master" }).append(slideLayout(layout)),
    slide({
      id: "colors",
      layout,
      themeOverride: { colors: { accent1: "#446688" } },
    }).append(
      chart({ ...pie, themeOverride: { colors: { accent1: "#6688AA" } } }),
      chart(unmapped),
    ),
  );
  const parts = unzipSync((await emit(await resolve(document))).pptx);
  const owners = [
    [
      "ppt/slideLayouts/slideLayout1.xml",
      "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
      undefined,
    ],
    ["ppt/slides/slide1.xml", "ppt/slides/_rels/slide1.xml.rels", 0],
    [chartPath, "ppt/charts/_rels/chart1.xml.rels", 0],
  ] as const;
  const type =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride";
  const external = `<Relationship Id="bad" Type="${type}" TargetMode="External" Target="https://example.invalid/theme.xml"/>`;
  const missing = `<Relationship Id="bad" Type="${type}" Target="../theme/absent.xml"/>`;

  for (const [replacement, keepsTheme, missingPart] of [
    [external + "$&", true, false],
    ["$&" + external, true, false],
    [external, false, false],
    [missing, false, true],
  ] as const) {
    const modified = { ...parts };
    for (const [, relsPart] of owners) {
      const rels = strFromU8(parts[relsPart]!);
      const internal =
        /<Relationship [^>]*Type="[^"]+\/themeOverride"[^>]*\/>/u;
      assert.match(rels, internal);
      modified[relsPart] = strToU8(rels.replace(internal, replacement));
    }
    const imported = await importPptx(zipSync(modified));
    for (const [part, , slideIndex] of owners) {
      const diagnostic = imported.report.diagnostics.find(
        (entry) =>
          entry.location.part === part &&
          "relationshipId" in entry &&
          entry.relationshipId === "bad",
      );
      assert.equal(
        diagnostic?.code,
        missingPart ? "missing-target-part" : "broken-relationship",
        part,
      );
      assert.equal(diagnostic.location.slideIndex, slideIndex);
      assert.match(diagnostic.location.xpath ?? "", /Relationship\[\d+\]$/u);
      if (diagnostic.code === "missing-target-part") {
        assert.equal(diagnostic.targetPart, "ppt/theme/absent.xml");
      }
    }
    const rebuilt = await validatePptx(
      (await emit(await resolve(imported.document))).pptx,
    );
    assert.deepEqual(rebuilt.errors, []);
    assert.equal(rebuilt.slides[0]?.objects.length, 2);
    assert.deepEqual(
      [
        rebuilt.masters?.[0]?.layouts[0]?.themeOverride?.colors.accent1,
        rebuilt.slides[0]?.themeOverride?.colors.accent1,
        rebuilt.slides[0]?.objects[0]?.chart?.themeOverride?.colors.accent1,
      ],
      keepsTheme
        ? ["#224466", "#446688", "#6688AA"]
        : [undefined, undefined, undefined],
    );
  }
});

it("diagnoses a corrupt chart theme relationship without losing the editable chart", async () => {
  const themed: ChartProps = {
    ...mapped,
    themeOverride: { fonts: { major: "Brand Sans" } },
  };
  const { pptx } = await emit(await resolve(vanillaDeck(themed)));
  const parts = unzipSync(pptx);
  const overridePart = "ppt/theme/themeOverride1.xml";
  const overrideXml = strFromU8(parts[overridePart]!);
  const damagedRoot = {
    ...parts,
    [overridePart]: strToU8(
      overrideXml
        .replace("<a:themeOverride ", "<a:theme ")
        .replace("</a:themeOverride>", "</a:theme>"),
    ),
  };
  const typePath = "[Content_Types].xml";
  const damagedType = {
    ...parts,
    [typePath]: strToU8(
      strFromU8(parts[typePath]!).replace(
        'ContentType="application/vnd.openxmlformats-officedocument.themeOverride+xml"',
        'ContentType="application/xml"',
      ),
    ),
  };
  const damagedFonts = {
    ...parts,
    [overridePart]: strToU8(
      overrideXml.replace(
        '<a:cs typeface="Brand Sans"',
        '<a:cs typeface="Other Sans"',
      ),
    ),
  };
  const { [overridePart]: _removed, ...missing } = parts;
  for (const [invalid, errorPart, errorCode] of [
    [damagedRoot, overridePart, "invalid-part-root"],
    [damagedType, typePath, "missing-content-type"],
    [damagedFonts, overridePart, "invalid-theme-font-slots"],
    [missing, overridePart, "missing-part"],
  ] as const) {
    const observed = await validatePptx(zipSync(invalid));
    assert.ok(
      observed.errors.some(
        ({ part, code }) => part === errorPart && code === errorCode,
      ),
      JSON.stringify(observed.errors),
    );
  }
  for (const [invalid, expectedCode, expectedPart] of [
    [damagedRoot, "corrupt-part", overridePart],
    [missing, "missing-target-part", chartPath],
  ] as const) {
    const imported = await importPptx(zipSync(invalid));
    assert.ok(
      imported.report.diagnostics.some(
        ({ location, code }) =>
          location.part === expectedPart && code === expectedCode,
      ),
    );
    assert.deepEqual(await pieColors(imported.document), expectedColors);
  }
});

it("rejects invalid chart theme overrides at resolution and at both codegen targets", async () => {
  for (const raw of [
    { colors: { extra: "#123456" } },
    { colors: { accent1: "tomato" } },
    { fonts: { minor: "major" } },
    { fonts: { majorEastAsian: "minor" } },
  ]) {
    const document = vanillaDeck({
      ...mapped,
      themeOverride: raw as ChartProps["themeOverride"],
    });
    await assert.rejects(
      () => resolve(document),
      (error) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "invalid-prop",
    );
    for (const target of ["vanilla", "react"] as const) {
      assert.throws(
        () => codegen(document, { target }),
        (error) =>
          error instanceof CodegenError &&
          error.diagnostics[0]?.code === "unexpressible-value" &&
          error.diagnostics[0].field?.startsWith("themeOverride."),
      );
    }
  }
});

it("resolves name-only chart theme fonts from bundled and enabled system faces", async () => {
  const data = readFileSync(
    new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
  );
  const explicit = font("Jost*", [{ data }]);
  const chartDeck = (minor: string | typeof explicit) =>
    deck().append(
      slide({ id: "chart" }).append(
        chart({
          ...pie,
          title: "Market",
          themeOverride: { fonts: { minor } },
        }),
      ),
    );
  for (const useSystemFonts of [false, true]) {
    const resolveNamed = createResolver(
      documentCapabilities,
      useSystemFonts
        ? []
        : [
            {
              family: "Jost*",
              weight: 400,
              style: "normal",
              load: async () => explicit.faces![0]!,
            },
          ],
      async () => [data],
    );
    const named = await resolveNamed(chartDeck("Jost*"), { useSystemFonts });
    const value = await resolveNamed(chartDeck(font("Jost*")), {
      useSystemFonts,
    });
    assert.deepEqual(value.report.fonts, named.report.fonts);
    assert.ok(
      value.report.fonts.some(
        ({ family, hasResource }) => family === "Jost*" && hasResource,
      ),
    );
    for (const embedFonts of [undefined, "subset", "full"] as const) {
      const fromName = await emit(named, { embedFonts });
      const fromValue = await emit(value, { embedFonts });
      assert.deepEqual(fromValue.pptx, fromName.pptx);
      assert.equal(
        Boolean(unzipSync(fromValue.pptx)["ppt/fonts/font1.fntdata"]),
        embedFonts !== undefined,
      );
    }
  }
});

it("embeds only selected chart theme faces and honors their embedding permissions", async () => {
  const regular = {
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  };
  const bold = {
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-700-Bold.ttf", import.meta.url),
    ),
  };
  const minor = font("Jost*", [regular, bold]);
  const major = font("Jost*", [bold], { embeddable: false });
  const chartDeck = (title: ChartProps["title"]) =>
    deck().append(
      slide({ id: "chart" }).append(
        chart({ ...pie, title, themeOverride: { fonts: { major, minor } } }),
      ),
    );
  const selected = await resolve(chartDeck("Market"));
  assert.deepEqual(
    selected.report.fonts.map(({ family, weight, hasResource }) => [
      family,
      weight,
      hasResource,
    ]),
    [["Jost*", 400, true]],
  );
  for (const embedFonts of ["subset", "full"] as const) {
    const { pptx } = await emit(selected, { embedFonts });
    const entries = unzipSync(pptx);
    assert.equal(
      Object.keys(entries).filter((path) => path.endsWith(".fntdata")).length,
      1,
    );
    assert.match(
      strFromU8(entries["ppt/presentation.xml"]!),
      /<p:embeddedFont><p:font typeface="Jost\*"[^>]*\/><p:regular[^>]*\/><\/p:embeddedFont>/u,
    );
  }
  const restricted = await resolve(
    chartDeck({
      text: "Market",
      style: { fontFamily: "major", fontWeight: 700 },
    }),
  );
  assert.ok(
    restricted.report.fonts.some(
      ({ family, weight, embeddable }) =>
        family === "Jost*" && weight === 700 && !embeddable,
    ),
  );
  await assert.rejects(
    emit(restricted, { embedFonts: "full" }),
    (error) =>
      error instanceof BuildError &&
      error.diagnostics.some(
        (diag) =>
          diag.code === "font-unavailable" &&
          diag.reason === "not-embeddable" &&
          diag.font.weight === 700,
      ),
  );
});
