import { readFileSync } from "node:fs";

import {
  BuildError,
  build,
  font,
  importPptx,
  linearGradient,
  preview,
  radialGradient,
} from "@officedk/pptxdk";
import {
  createCodegen,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import { Chart, Deck, P, Slide, Span, Text } from "@officedk/pptxdk/react";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";

it("writes text outlines before gradient fills and text shadows", async () => {
  const result = await build(
    <Deck>
      <Slide id="effects">
        <Text
          style={{
            width: 200,
            height: 70,
            color: linearGradient(90, "#F00000", "#0000FF"),
            textStroke: { color: "#000000", width: 2, style: "dashed" },
            textShadow: { distance: 3 },
          }}
        >
          <P>Gradient text</P>
          <P />
        </Text>
      </Slide>
    </Deck>,
  );
  const xml = strFromU8(unzipSync(result.pptx)["ppt/slides/slide1.xml"]!);
  const propertyTags = ["rPr", "defRPr", "endParaRPr"];
  for (const tag of propertyTags) {
    const properties = new RegExp(`<a:${tag}[^>]*>(.*?)</a:${tag}>`, "u").exec(
      xml,
    )?.[1];
    expect(properties).toMatch(
      /^<a:ln w="19050">.*?<a:prstDash val="dash"\/>.*?<\/a:ln><a:gradFill.*?<\/a:gradFill><a:effectLst>.*?<\/a:effectLst><a:latin/u,
    );
  }
});

const linear = linearGradient(180, "#F00000", "#0000FF");
const radial = radialGradient("#EFEFFF", "#102030");
const face = font("Jost*", [
  {
    weight: 400,
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

it("replaces inherited text fills in either direction and clears outlines without changing text metrics", async () => {
  const author = (outlined: boolean) => (
    <Deck width={420} height={280}>
      <Slide id="effects">
        <Text
          id="copy"
          style={{
            width: 300,
            height: 140,
            fontFamily: face,
            fontSize: 24,
            color: linear,
            textDecoration: "underline",
            ...(outlined
              ? {
                  textStroke: {
                    color: "#000000",
                    width: 2,
                    style: "dashed",
                  } as const,
                }
              : {}),
          }}
        >
          <P style={{ list: { type: "bullet", character: "+" } }}>
            <Span>Gradient</Span>
            <Span style={{ color: "#147A00", textStroke: "none" }}>Solid</Span>
          </P>
          <P style={{ color: "#147A00" }}>
            <Span
              style={{
                color: radial,
                textStroke: { color: "#000000", width: 0 },
              }}
            >
              Radial
            </Span>
          </P>
        </Text>
      </Slide>
    </Deck>
  );
  const [withOutline, withoutOutline] = await Promise.all([
    preview(author(true)),
    preview(author(false)),
  ]);
  const page = withOutline.pages[0]!;
  expect(page.errors).toEqual([]);
  expect(page.nodes[0]?.textMetrics).toBeDefined();
  expect(page.nodes[0]?.textMetrics).toEqual(
    withoutOutline.pages[0]?.nodes[0]?.textMetrics,
  );
  const svg = page.svg!;
  const definition =
    /<linearGradient id="([^"]+)" gradientUnits="userSpaceOnUse" x1="[^"]+" y1="([^"]+)" x2="[^"]+" y2="([^"]+)"/u.exec(
      svg,
    );
  expect(definition).not.toBeNull();
  expect(Number(definition![3])).toBeGreaterThan(Number(definition![2]));
  const filledGlyphs = [
    ...svg.matchAll(/<path[^>]+fill="url\(#([^)]*)\)"[^>]*\/>/gu),
  ];
  expect(
    filledGlyphs.filter((match) => match[1] === definition![1]).length,
  ).toBeGreaterThan(8);
  expect(filledGlyphs.every((match) => !match[0].includes("transform="))).toBe(
    true,
  );
  expect(svg).toMatch(
    /<rect[^>]+fill="url\(#[^)]*\)" stroke="#000000" stroke-opacity="1" stroke-width="2" stroke-dasharray="8 6"/u,
  );
  expect(svg).toMatch(/<path[^>]+fill="#147A00"[^>]+transform=/u);
  const radialId = /<radialGradient id="([^"]+)"/u.exec(svg)?.[1];
  expect(radialId).toBeDefined();
  expect(
    filledGlyphs
      .filter((match) => match[1] === radialId)
      .every((match) => !match[0].includes("stroke-width")),
  ).toBe(true);
});

it("generates vanilla and React gradient calls with only the text capability selected", async () => {
  const doc = deck().append(
    slide({ id: "effects" }).append(
      text("Solid and gradient", {
        style: { width: 260, height: 50, color: radial, textStroke: "none" },
      }),
    ),
  );
  const generate = createCodegen(await selectCapabilities(["text"]));
  for (const target of ["vanilla", "react"] as const) {
    const result = generate(doc, { target });
    expect(result.files[result.entry]).toMatch(/color: radialGradient\(/u);
  }
});

it("reports typed build errors for invalid text gradient stops and outline widths", async () => {
  for (const style of [
    { color: linearGradient(90, "#001122") },
    {
      color: linearGradient(
        90,
        { color: "#001122", position: -0.1 },
        "#335566",
      ),
    },
    { textStroke: { color: "#001122", width: -1 } } as const,
    { textStroke: { color: "#001122", width: 2500 } } as const,
  ]) {
    await expect(
      build(
        <Deck>
          <Slide id="invalid">
            <Text style={{ width: 210, height: 40, ...style }}>
              Invalid effects
            </Text>
          </Slide>
        </Deck>,
      ),
    ).rejects.toBeInstanceOf(BuildError);
  }
});

it("isolates an unsupported imported text fill while preserving adjacent gradients and outlines", async () => {
  const stroke = { color: "#334455", width: 3 } as const;
  const result = await build(
    deck().append(
      slide({ id: "external-fill" }).append(
        text("Unsupported fill", {
          style: { width: 240, height: 46, color: linear, textStroke: stroke },
        }),
        text("Retained fill", {
          style: { width: 240, height: 46, color: radial, textStroke: stroke },
        }),
      ),
    ),
  );
  const slidePart = "ppt/slides/slide1.xml";
  const archive = unzipSync(result.pptx);
  archive[slidePart] = strToU8(
    strFromU8(archive[slidePart]!).replace(
      /<a:gradFill[^>]*>.*?<\/a:gradFill>/u,
      '<a:pattFill prst="pct5"/>',
    ),
  );
  const external = zipSync(archive);
  const pendingImport = importPptx(external);
  external.fill(0);
  const imported = await pendingImport;
  expect(imported.report.diagnostics).toEqual([
    expect.objectContaining({
      code: "unconsumed-xml",
      localName: "pattFill",
      location: expect.objectContaining({ part: slidePart }),
    }),
  ]);
  const rebuilt = await build(imported.document);
  const xml = strFromU8(unzipSync(rebuilt.pptx)[slidePart]!);
  expect(xml).toContain("Unsupported fill");
  expect(xml).toContain("Retained fill");
  expect(xml.match(/<a:ln w="28575">/gu)).toHaveLength(2);
  expect(xml.match(/<a:gradFill[ >]/gu)).toHaveLength(1);
  expect(xml).toContain('<a:path path="circle">');
});

it("round-trips color and stroke overrides on independent chart series and point labels", async () => {
  const result = await build(
    <Deck>
      <Slide id="chart-effects">
        <Chart
          style={{
            width: 450,
            height: 300,
            color: "#202020",
            textStroke: { color: "#444444", width: 1 },
          }}
          groups={[
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["A", "B"] },
              dataLabels: { value: true, style: { color: linear } },
              series: [
                {
                  name: "First",
                  values: [2, 4],
                  dataLabels: {
                    style: {
                      color: radial,
                      textStroke: {
                        color: "#946A00",
                        width: 3,
                        style: "dotted",
                      },
                    },
                  },
                  points: {
                    0: {
                      dataLabels: {
                        style: { color: linear, textStroke: "none" },
                      },
                    },
                  },
                },
                {
                  name: "Second",
                  values: [4, 2],
                  dataLabels: {
                    style: {
                      textStroke: {
                        color: "#004F84",
                        width: 4,
                        style: "dashed",
                      },
                    },
                  },
                },
              ],
            },
          ]}
        />
      </Slide>
    </Deck>,
  );
  const imported = await importPptx(result.pptx);
  expect(imported.report.diagnostics).toEqual([]);
  const rebuilt = await build(imported.document);
  for (const pptx of [result.pptx, rebuilt.pptx]) {
    const xml = strFromU8(unzipSync(pptx)["ppt/charts/chart1.xml"]!);
    const series = [...xml.matchAll(/<c:ser>(.*?)<\/c:ser>/gu)].map(
      (match) => match[1]!,
    );
    expect(series).toHaveLength(2);
    const point = /<c:dLbl>(.*?)<\/c:dLbl>/u.exec(series[0]!)?.[1];
    expect(point).toMatch(
      /<a:defRPr[^>]*><a:ln><a:noFill\/><\/a:ln><a:gradFill.*?<a:lin/u,
    );
    expect(series[0]).toMatch(
      /<a:defRPr[^>]*><a:ln w="28575">.*?val="sysDot".*?<\/a:ln><a:gradFill.*?<a:path path="circle"/u,
    );
    expect(series[1]).toMatch(
      /<a:defRPr[^>]*><a:ln w="38100">.*?val="dash".*?<\/a:ln><a:gradFill.*?<a:lin/u,
    );
  }
});
