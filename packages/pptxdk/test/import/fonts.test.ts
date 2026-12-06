import assert from "node:assert/strict";

import { DeckContainer, importPptx, type Font } from "@officedk/pptxdk";
import { strToU8, zipSync } from "fflate";
import { describe, it } from "vitest";

import {
  A_NS,
  OPC_REL_NS,
  P_NS,
  REL_FONT,
  REL_OFFICE_DOCUMENT,
  REL_SLIDE,
  REL_SLIDE_MASTER,
  REL_THEME,
  R_NS,
} from "./helpers.ts";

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
      `<p:sldMaster xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst/><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>`,
    ),
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_THEME}" Target="../theme/theme1.xml"/>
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
});
