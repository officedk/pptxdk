import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { importPptx } from "@officedk/pptxdk";
import type { CommonNode } from "@officedk/pptxdk";
import { font } from "@officedk/pptxdk";
import { chart, deck, shape, slide } from "@officedk/pptxdk/vanilla";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";

import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import { Chart, Deck, Shape, Slide } from "../../../adapters.ts";

const chartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const extendedNamespace =
  "http://schemas.microsoft.com/office/drawing/2014/chartex";
const extendedRelationship =
  "http://schemas.microsoft.com/office/2014/relationships/chartEx";

const jostFont = font("Jost*", [
  {
    data: readFileSync(
      new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
    ),
  },
]);

const style = {
  position: "absolute" as const,
  left: 10,
  top: 10,
  width: 360,
  height: 220,
  fontFamily: jostFont,
  fontSize: 11,
};

const group = {
  kind: "column",
  data: { kind: "shared-categories", categories: ["One", "Two"] },
  series: [
    {
      name: "Counts",
      values: [1, 3],
      points: { 1: { color: "#224466" } },
    },
  ],
} as const;

function page(index: number) {
  return {
    id: `import-${index}`,
    chartId: `Subject ${index}`,
    neighborId: `Neighbor ${index}`,
  };
}
const pages = [1, 2, 3, 4].map(page);

function chartProps(index: number) {
  return {
    id: `subject-${index}`,
    name: `Subject ${index}`,
    title: { text: `Subject ${index}` },
    legend: "bottom",
    style,
    groups: [group],
  } as const;
}

function neighborProps(index: number) {
  return {
    id: `neighbor-${index}`,
    name: `Neighbor ${index}`,
    geometry: "rect",
    style: {
      position: "absolute",
      left: 390,
      top: 10,
      width: 50,
      height: 50,
      background: "#94A3B8",
    },
  } as const;
}

function collectIdentifiers(node: CommonNode, found: Set<string>): void {
  const props = node.props as {
    readonly id?: unknown;
    readonly name?: unknown;
  };
  for (const value of [props.id, props.name]) {
    if (typeof value === "string") found.add(value);
  }
  for (const child of node.children) {
    if (typeof child === "object" && child !== null && "props" in child) {
      collectIdentifiers(child as CommonNode, found);
    }
  }
}

async function importedIdentifiers(bytes: Uint8Array): Promise<{
  readonly identifiers: ReadonlySet<string>;
  readonly diagnostics: readonly {
    readonly code: string;
    readonly slideIndex: number | undefined;
    readonly localName: string | undefined;
  }[];
}> {
  const imported = await importPptx(new Uint8Array(bytes));
  const identifiers = new Set<string>();
  collectIdentifiers(imported.document, identifiers);
  return {
    identifiers,
    diagnostics: imported.report.diagnostics.map((diagnostic) => ({
      code: diagnostic.code,
      slideIndex:
        "slideIndex" in diagnostic.location
          ? diagnostic.location.slideIndex
          : undefined,
      localName: "localName" in diagnostic ? diagnostic.localName : undefined,
    })),
  };
}

export const chartImportIntegrityScenario: CapabilityScenario = {
  id: "chart-import-integrity",
  capability: "chart",
  description:
    "Dual-author import integrity for unsupported classic chart extensions, a corrupt chart root, malformed chart text attributes, and a direct chartEx part while sibling shapes survive.",
  visualCheckpoints: [
    "Four slides each contain an editable column chart beside a rectangular neighbor shape.",
  ],
  nativeCheckpoints: [
    "Open the authored deck in PowerPoint/WPS and confirm the four native column charts and neighbor shapes remain editable.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 640, height: 360 },
      ...pages.map(({ id }, index) =>
        createElement(
          Slide,
          { id },
          createElement(Chart, chartProps(index + 1)),
          createElement(Shape, neighborProps(index + 1)),
        ),
      ),
    );
  },
  document() {
    return deck({ width: 640, height: 360 }).append(
      ...pages.map(({ id }, index) =>
        slide({ id }).append(
          chart(chartProps(index + 1)),
          shape(neighborProps(index + 1)),
        ),
      ),
    );
  },
  async assert({ pptx }) {
    const files = unzipSync(pptx);
    const chartPart = (index: number) => `ppt/charts/chart${index}.xml`;
    const slidePart = (index: number) => `ppt/slides/slide${index}.xml`;
    const relsPart = (index: number) =>
      `ppt/slides/_rels/slide${index + 1}.xml.rels`;

    const classic = strFromU8(files[chartPart(1)]!)
      .replace(
        "<c:barChart>",
        "<c:pie3DChart/><c:surfaceChart/><c:bar3DChart/><c:barChart>",
      )
      .replace(
        '<a:solidFill><a:srgbClr val="224466"/></a:solidFill>',
        '<a:pattFill prst="pct25"/>',
      )
      .replace("</c:legend>", "<c:spPr><a:blipFill/></c:spPr></c:legend>")
      .replace(
        "</c:ser>",
        '<c:extLst><c:ext uri="{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}"><c14:invertSolidFillFmt xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:spPr/></c14:invertSolidFillFmt></c:ext></c:extLst></c:ser>',
      );
    files[chartPart(1)] = strToU8(classic);

    files[chartPart(2)] = strToU8(
      strFromU8(files[chartPart(2)]!).replaceAll("c:chartSpace", "c:otherRoot"),
    );

    const malformedText = strFromU8(files[chartPart(3)]!)
      .replace(/(<c:txPr>[\s\S]*?<a:defRPr[^>]*)\bsz="\d+"/u, '$1sz="-50"')
      .replace(
        /(<c:txPr>[\s\S]*?<a:defRPr[^>]*>)/u,
        '$1<a:ln w="12700"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill></a:ln>',
      );
    files[chartPart(3)] = strToU8(malformedText);

    const extendedPart = "ppt/charts/extended.xml";
    files[extendedPart] = strToU8(
      `<cx:chartSpace xmlns:cx="${extendedNamespace}"><cx:chart/></cx:chartSpace>`,
    );
    files[relsPart(3)] = strToU8(
      strFromU8(files[relsPart(3)]!).replace(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"',
        extendedRelationship + '"',
      ),
    );
    const extendedSlide = strFromU8(files[slidePart(4)]!).replace(
      /<p:graphicFrame>.*?<\/p:graphicFrame>/su,
      (frame) =>
        frame
          .replaceAll(chartNamespace, extendedNamespace)
          .replace("<c:chart xmlns:c=", "<cx:chart xmlns:cx="),
    );
    files[slidePart(4)] = strToU8(extendedSlide);

    const classicImport = await importedIdentifiers(zipSync(files));
    const classicLossNames = classicImport.diagnostics
      .filter((diagnostic) => diagnostic.slideIndex === 0)
      .map((diagnostic) => diagnostic.localName)
      .filter((name): name is string => name !== undefined);
    for (const name of [
      "pie3DChart",
      "surfaceChart",
      "bar3DChart",
      "pattFill",
      "blipFill",
      "invertSolidFillFmt",
    ]) {
      assert.ok(
        classicLossNames.includes(name),
        `expected unsupported ${name} on the classic chart`,
      );
    }
    assert.ok(classicImport.identifiers.has("Subject 1"));
    assert.ok(classicImport.identifiers.has("Neighbor 1"));

    const corruptImport = await importedIdentifiers(zipSync(files));
    assert.ok(
      corruptImport.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "corrupt-part" && diagnostic.slideIndex === 1,
      ),
    );
    assert.equal(corruptImport.identifiers.has("Subject 2"), false);
    assert.ok(corruptImport.identifiers.has("Neighbor 2"));

    const textImport = await importedIdentifiers(zipSync(files));
    assert.ok(
      textImport.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "invalid-xml-value" &&
          diagnostic.slideIndex === 2,
      ),
    );
    assert.ok(
      textImport.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "unsupported-mechanism" &&
          diagnostic.slideIndex === 2,
      ),
    );
    assert.ok(textImport.identifiers.has("Subject 3"));
    assert.ok(textImport.identifiers.has("Neighbor 3"));

    const extendedImport = await importedIdentifiers(zipSync(files));
    assert.ok(
      extendedImport.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "unsupported-mechanism" &&
          diagnostic.slideIndex === 3,
      ),
    );
    assert.equal(extendedImport.identifiers.has("Subject 4"), false);
    assert.ok(extendedImport.identifiers.has("Neighbor 4"));
  },
};
