import { strToU8, zipSync } from "fflate";

export const OPC_REL_NS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
export const MC_NS =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";
export const P_NS =
  "http://schemas.openxmlformats.org/presentationml/2006/main";
export const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const P14_NS =
  "http://schemas.microsoft.com/office/powerpoint/2010/main";
export const REL_NOTES_MASTER =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster";
export const REL_HANDOUT_MASTER =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/handoutMaster";
export const REL_THEME_OVERRIDE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride";
export const DIAGRAM_NS =
  "http://schemas.openxmlformats.org/drawingml/2006/diagram";
export const REL_OFFICE_DOCUMENT =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
export const REL_SLIDE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
export const REL_SLIDE_LAYOUT =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
export const REL_SLIDE_MASTER =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
export const REL_THEME =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
export const REL_FONT =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font";
export const REL_IMAGE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
export const REL_HYPERLINK =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
export const REL_DIAGRAM_DATA =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData";

/** Minimal Transitional package with an empty slide, used to drive package-level import diagnostics. */
export function minimalTransitionalPptx(options?: {
  readonly slideContent?: string;
  readonly slideRelsXml?: string;
  readonly presRelsXml?: string;
  readonly presentationXml?: string;
  readonly rootRelsXml?: string;
  readonly omitRootRels?: boolean;
  readonly omitPresentation?: boolean;
  readonly omitSlide1?: boolean;
}): Uint8Array {
  const rootRels =
    options?.rootRelsXml ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="ppt/presentation.xml"/>
</Relationships>`;

  const presentation =
    options?.presentationXml ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;

  const presRels =
    options?.presRelsXml ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId2" Type="${REL_SLIDE}" Target="slides/slide1.xml"/>
</Relationships>`;

  const slide1 =
    options?.slideContent ??
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}">
  <p:cSld name="intro">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;

  const entries: Record<string, Uint8Array> = {};
  if (!options?.omitRootRels) {
    entries["_rels/.rels"] = strToU8(rootRels);
  }
  if (!options?.omitPresentation) {
    entries["ppt/presentation.xml"] = strToU8(presentation);
  }
  entries["ppt/_rels/presentation.xml.rels"] = strToU8(presRels);
  if (!options?.omitSlide1) {
    entries["ppt/slides/slide1.xml"] = strToU8(slide1);
  }
  if (options?.slideRelsXml !== undefined) {
    entries["ppt/slides/_rels/slide1.xml.rels"] = strToU8(options.slideRelsXml);
  }
  return zipSync(entries);
}
