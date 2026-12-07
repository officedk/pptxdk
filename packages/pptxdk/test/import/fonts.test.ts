import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  DeckContainer,
  importPptx,
  resolve,
  type Font,
} from "@officedk/pptxdk";
import { paint } from "@officedk/pptxdk/preview";
import { strToU8, zipSync } from "fflate";
import { describe, it } from "vitest";

import {
  patchSfntOs2AndPost,
  replaceSfntNameTable,
} from "../acceptance/sfnt-test-helpers.ts";
import {
  A_NS,
  OPC_REL_NS,
  P_NS,
  REL_FONT,
  REL_OFFICE_DOCUMENT,
  REL_SLIDE,
  REL_SLIDE_LAYOUT,
  REL_SLIDE_MASTER,
  REL_THEME,
  R_NS,
} from "./helpers.ts";

const jostBookBytes = new Uint8Array(
  readFileSync(new URL("../assets/fonts/Jost-400-Book.ttf", import.meta.url)),
);

function buildSyntheticTtf(): Uint8Array {
  // Minimal SFNT header with TrueType signature 0x00010000 and 1 dummy table record.
  const bytes = new Uint8Array(64);
  const view = new DataView(bytes.buffer);
  view.setUint32(0, 0x00010000, false);
  view.setUint16(4, 1, false);
  return bytes;
}

function wrapInEot(
  payload: Uint8Array,
  options: {
    readonly version?: number;
    readonly flags?: number;
    readonly weight?: number;
    readonly italic?: number;
    readonly magic?: number;
  } = {},
): Uint8Array {
  const headerSize = 114;
  const totalSize = headerSize + payload.byteLength;
  const out = new Uint8Array(totalSize);
  const view = new DataView(out.buffer);
  view.setUint32(0, totalSize, true);
  view.setUint32(4, payload.byteLength, true);
  view.setUint32(8, options.version ?? 0x00020002, true);
  view.setUint32(12, options.flags ?? 0, true);
  out[27] = options.italic ?? 0;
  view.setUint32(28, options.weight ?? 400, true);
  view.setUint16(34, options.magic ?? 0x504c, true);
  view.setUint32(headerSize - 18, 0x50475342, true);
  out.set(payload, headerSize);
  return out;
}

function buildFontPackage(options: {
  readonly embeddedFontLstXml: string;
  readonly presRelsExtraXml?: string;
  readonly fontParts?: Readonly<Record<string, Uint8Array>>;
  readonly slideContent?: string;
  readonly themeFonts?: {
    readonly major: string;
    readonly minor: string;
    readonly majorEastAsian?: string;
    readonly minorEastAsian?: string;
  };
}): Uint8Array {
  const entries: Record<string, Uint8Array> = {
    "_rels/.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="ppt/presentation.xml"/>
</Relationships>`,
    ),
    "ppt/presentation.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}" embedTrueTypeFonts="1" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  ${options.embeddedFontLstXml}
</p:presentation>`,
    ),
    "ppt/_rels/presentation.xml.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_SLIDE_MASTER}" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="${REL_SLIDE}" Target="slides/slide1.xml"/>
  ${options.presRelsExtraXml ?? ""}
</Relationships>`,
    ),
    "ppt/slideMasters/slideMaster1.xml": strToU8(
      `<p:sldMaster xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId2"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>`,
    ),
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_THEME}" Target="../theme/theme1.xml"/>
  <Relationship Id="rId2" Type="${REL_SLIDE_LAYOUT}" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`,
    ),
    "ppt/slideLayouts/slideLayout1.xml": strToU8(
      `<p:sldLayout xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}" type="blank"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`,
    ),
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_SLIDE_MASTER}" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`,
    ),
    "ppt/slides/_rels/slide1.xml.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_SLIDE_LAYOUT}" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`,
    ),
    "ppt/theme/theme1.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="${A_NS}" name="Custom">
  <a:themeElements>
    <a:clrScheme name="Custom"/>
    <a:fontScheme name="Custom">
      <a:majorFont><a:latin typeface="${options.themeFonts?.major ?? "Aptos Display"}"/><a:ea typeface="${options.themeFonts?.majorEastAsian ?? options.themeFonts?.major ?? "Aptos Display"}"/></a:majorFont>
      <a:minorFont><a:latin typeface="${options.themeFonts?.minor ?? "Aptos"}"/><a:ea typeface="${options.themeFonts?.minorEastAsian ?? options.themeFonts?.minor ?? "Aptos"}"/></a:minorFont>
    </a:fontScheme>
  </a:themeElements>
</a:theme>`,
    ),
    "ppt/slides/slide1.xml": strToU8(
      options.slideContent ??
        `<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sld>`,
    ),
  };
  for (const [part, bytes] of Object.entries(options.fontParts ?? {})) {
    entries[part] = bytes;
  }
  return zipSync(entries);
}

describe("Import embedded fonts and theme font schemes", () => {
  it("reads <p:embeddedFontLst>, theme fontScheme, and reports missing/broken font relationships without aborting", async () => {
    const ttf = buildSyntheticTtf();
    const fntBytes = wrapInEot(ttf);
    const zipBytes = buildFontPackage({
      embeddedFontLstXml: `
        <p:embeddedFontLst>
          <p:embeddedFont>
            <p:font typeface="Jost*" pitchFamily="34" charset="0"/>
            <p:regular r:id="rId10"/>
            <p:bold r:id="rId11"/>
            <p:italic r:id="rId999"/>
          </p:embeddedFont>
        </p:embeddedFontLst>`,
      presRelsExtraXml: `
        <Relationship Id="rId10" Type="${REL_FONT}" Target="fonts/font1.fntdata"/>
        <Relationship Id="rId11" Type="${REL_FONT}" Target="fonts/missing.fntdata"/>`,
      fontParts: { "ppt/fonts/font1.fntdata": fntBytes },
      themeFonts: { major: "Jost*", minor: "Jost*" },
    });

    const result = await importPptx(zipBytes);
    zipBytes.fill(0);

    const document = result.document as DeckContainer;
    const family = (value: string | Font | undefined): string | undefined =>
      typeof value === "string" ? value : value?.family;
    assert.equal(document.kind, "deck");
    assert.equal(family(document.masters[0]?.theme?.fonts?.major), "Jost*");
    assert.equal(family(document.masters[0]?.theme?.fonts?.minor), "Jost*");

    assert.ok(
      result.report.diagnostics.some(
        (d) => d.code === "missing-target-part" && d.relationshipId === "rId11",
      ),
    );
    assert.ok(
      result.report.diagnostics.some(
        (d) =>
          d.code === "broken-relationship" && d.relationshipId === "rId999",
      ),
    );

    const dualZip = buildFontPackage({
      embeddedFontLstXml: "",
      themeFonts: {
        major: "Jost*",
        minor: "Jost*",
        majorEastAsian: "PingFang SC",
        minorEastAsian: "Noto Sans CJK SC",
      },
    });
    const dualResult = await importPptx(dualZip);
    dualZip.fill(0);
    const dualTheme = (dualResult.document as DeckContainer).masters[0]?.theme;
    assert.equal(family(dualTheme?.fonts?.majorEastAsian), "PingFang SC");
    assert.equal(family(dualTheme?.fonts?.minorEastAsian), "Noto Sans CJK SC");
  });

  it("resolves pseudo-bold-italic and pseudo-bold embedded subset collisions by falling back to slot semantics and omits unresolvable duplicates", async () => {
    const withDistinctVersion = (bytes: Uint8Array, version: string) =>
      replaceSfntNameTable(bytes, [
        {
          platformID: 3,
          encodingID: 1,
          languageID: 0x0409,
          nameID: 1,
          value: "Jost*",
        },
        {
          platformID: 3,
          encodingID: 1,
          languageID: 0x0409,
          nameID: 2,
          value: "Regular",
        },
        {
          platformID: 3,
          encodingID: 1,
          languageID: 0x0409,
          nameID: 4,
          value: "Jost* Regular",
        },
        {
          platformID: 3,
          encodingID: 1,
          languageID: 0x0409,
          nameID: 5,
          value: version,
        },
      ]);

    const italicSubsetA = patchSfntOs2AndPost(
      withDistinctVersion(jostBookBytes, "1.0-italic-a"),
      { weightClass: 400, italic: true, bold: false, italicAngle: -12 },
    );
    const italicSubsetB = patchSfntOs2AndPost(
      withDistinctVersion(jostBookBytes, "1.0-italic-b"),
      { weightClass: 400, italic: true, bold: false, italicAngle: -12 },
    );
    const regularSubsetA = withDistinctVersion(jostBookBytes, "1.0-reg-a");
    const regularSubsetB = withDistinctVersion(jostBookBytes, "1.0-reg-b");
    const boldSubsetA = patchSfntOs2AndPost(
      withDistinctVersion(jostBookBytes, "1.0-bold-a"),
      { weightClass: 700, bold: true, italic: false, italicAngle: 0 },
    );
    const boldSubsetB = patchSfntOs2AndPost(
      withDistinctVersion(jostBookBytes, "1.0-bold-b"),
      { weightClass: 700, bold: true, italic: false, italicAngle: 0 },
    );

    const styledSlideXml = `<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="4572000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r><a:rPr lang="en-US" sz="1800" i="1"><a:latin typeface="Jost*"/></a:rPr><a:t>Italic </a:t></a:r>
            <a:r><a:rPr lang="en-US" sz="1800" b="1" i="1"><a:latin typeface="Jost*"/></a:rPr><a:t>BoldItalic</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`;

    // Case 1: <p:italic> and <p:boldItalic> both embed 400 italic subsets.
    const pseudoBoldItalicZip = buildFontPackage({
      embeddedFontLstXml: `
        <p:embeddedFontLst>
          <p:embeddedFont>
            <p:font typeface="Jost*" pitchFamily="34" charset="0"/>
            <p:regular r:id="rId10"/>
            <p:italic r:id="rId11"/>
            <p:boldItalic r:id="rId12"/>
          </p:embeddedFont>
        </p:embeddedFontLst>`,
      presRelsExtraXml: `
        <Relationship Id="rId10" Type="${REL_FONT}" Target="fonts/font1.fntdata"/>
        <Relationship Id="rId11" Type="${REL_FONT}" Target="fonts/font2.fntdata"/>
        <Relationship Id="rId12" Type="${REL_FONT}" Target="fonts/font3.fntdata"/>`,
      fontParts: {
        "ppt/fonts/font1.fntdata": wrapInEot(regularSubsetA),
        "ppt/fonts/font2.fntdata": wrapInEot(italicSubsetA, { italic: 1 }),
        "ppt/fonts/font3.fntdata": wrapInEot(italicSubsetB, {
          weight: 700,
          italic: 1,
        }),
      },
      slideContent: styledSlideXml,
      themeFonts: { major: "Jost*", minor: "Jost*" },
    });

    const biImported = await importPptx(pseudoBoldItalicZip);
    const biDeck = biImported.document as DeckContainer;
    const biFont = biDeck.masters[0]?.theme?.fonts?.minor as Font | undefined;
    assert.ok(biFont !== undefined && typeof biFont === "object");
    assert.equal(biFont.substitute, true);
    assert.deepEqual(
      biFont.faces?.map((face) => [face.weight, face.style]),
      [
        [400, "normal"],
        [400, "italic"],
        [700, "italic"],
      ],
    );

    const biResolved = await resolve(biDeck);
    assert.ok(
      biResolved.report.fonts.some(
        (usage) =>
          usage.family === "Jost*" &&
          usage.weight === 400 &&
          usage.style === "italic",
      ),
    );
    assert.ok(
      biResolved.report.fonts.some(
        (usage) =>
          usage.family === "Jost*" &&
          usage.weight === 700 &&
          usage.style === "italic",
      ),
    );
    const biPainted = await paint(biResolved);
    assert.deepEqual(biPainted.pages[0]?.errors, []);
    assert.ok(biPainted.pages[0]?.svg?.includes("<path "));

    // Case 2: <p:regular> and <p:bold> both embed 400 normal subsets.
    const pseudoBoldZip = buildFontPackage({
      embeddedFontLstXml: `
        <p:embeddedFontLst>
          <p:embeddedFont>
            <p:font typeface="Jost*" pitchFamily="34" charset="0"/>
            <p:regular r:id="rId10"/>
            <p:bold r:id="rId11"/>
          </p:embeddedFont>
        </p:embeddedFontLst>`,
      presRelsExtraXml: `
        <Relationship Id="rId10" Type="${REL_FONT}" Target="fonts/font1.fntdata"/>
        <Relationship Id="rId11" Type="${REL_FONT}" Target="fonts/font2.fntdata"/>`,
      fontParts: {
        "ppt/fonts/font1.fntdata": wrapInEot(regularSubsetA),
        "ppt/fonts/font2.fntdata": wrapInEot(regularSubsetB, { weight: 700 }),
      },
      slideContent: `<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Body"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="4572000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p>
          <a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Jost*"/></a:rPr><a:t>Reg </a:t></a:r>
          <a:r><a:rPr lang="en-US" sz="1800" b="1"><a:latin typeface="Jost*"/></a:rPr><a:t>Bold</a:t></a:r>
        </a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
      themeFonts: { major: "Jost*", minor: "Jost*" },
    });

    const boldImported = await importPptx(pseudoBoldZip);
    const boldDeck = boldImported.document as DeckContainer;
    const boldFont = boldDeck.masters[0]?.theme?.fonts?.minor as
      | Font
      | undefined;
    assert.ok(boldFont !== undefined && typeof boldFont === "object");
    assert.equal(boldFont.substitute, true);
    assert.deepEqual(
      boldFont.faces?.map((face) => [face.weight, face.style]),
      [
        [400, "normal"],
        [700, "normal"],
      ],
    );
    const boldResolved = await resolve(boldDeck);
    const boldPainted = await paint(boldResolved);
    assert.deepEqual(boldPainted.pages[0]?.errors, []);

    // Case 3: <p:regular> already occupies (700, normal) and <p:bold> also carries (700, normal),
    // so even slot fallback collides; omit the duplicate face with a structured diagnostic.
    const unresolvableDuplicateZip = buildFontPackage({
      embeddedFontLstXml: `
        <p:embeddedFontLst>
          <p:embeddedFont>
            <p:font typeface="Jost*" pitchFamily="34" charset="0"/>
            <p:regular r:id="rId10"/>
            <p:bold r:id="rId11"/>
          </p:embeddedFont>
        </p:embeddedFontLst>`,
      presRelsExtraXml: `
        <Relationship Id="rId10" Type="${REL_FONT}" Target="fonts/font1.fntdata"/>
        <Relationship Id="rId11" Type="${REL_FONT}" Target="fonts/font2.fntdata"/>`,
      fontParts: {
        "ppt/fonts/font1.fntdata": wrapInEot(boldSubsetA, { weight: 700 }),
        "ppt/fonts/font2.fntdata": wrapInEot(boldSubsetB, { weight: 700 }),
      },
      themeFonts: { major: "Jost*", minor: "Jost*" },
    });

    const dupImported = await importPptx(unresolvableDuplicateZip);
    const dupDeck = dupImported.document as DeckContainer;
    const dupFont = dupDeck.masters[0]?.theme?.fonts?.minor as Font | undefined;
    assert.ok(dupFont !== undefined && typeof dupFont === "object");
    assert.deepEqual(
      dupFont.faces?.map((face) => [face.weight, face.style]),
      [[700, "normal"]],
    );
    assert.ok(
      dupImported.report.diagnostics.some(
        (d) =>
          d.code === "unsupported-mechanism" &&
          d.disposition === "omitted" &&
          d.localName === "bold",
      ),
    );
    await resolve(dupDeck);
  });
});
