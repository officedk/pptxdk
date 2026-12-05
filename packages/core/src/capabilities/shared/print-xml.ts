import type { DeckEmitContext } from "#/kernel/capability.ts";
import { themeXml, xmlDocument, xmlEscape } from "#/kernel/pptx-write/xml.ts";
import type { Theme } from "#/kernel/theme.ts";

const drawingNamespace =
  "http://schemas.openxmlformats.org/drawingml/2006/main";
const presentationNamespace =
  "http://schemas.openxmlformats.org/presentationml/2006/main";
const relationshipNamespace =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const notesMasterContentType =
  "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";
export const notesSlideContentType =
  "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
const themeContentType =
  "application/vnd.openxmlformats-officedocument.theme+xml";
export const notesMasterRelationshipType = `${relationshipNamespace}/notesMaster`;
export const notesSlideRelationshipType = `${relationshipNamespace}/notesSlide`;
const themeRelationshipType = `${relationshipNamespace}/theme`;
export const slideRelationshipType = `${relationshipNamespace}/slide`;
const notesMasterPathTemplate = "ppt/notesMasters/notesMaster{n}.xml";
export const notesSlidePathTemplate = "ppt/notesSlides/notesSlide{n}.xml";
const themePathTemplate = "ppt/theme/theme{n}.xml";

const colorMap =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';

export const hiddenPrintHeaderFooter =
  '<p:hf hdr="0" ftr="0" dt="0" sldNum="0"/>';

/**
 * Standard `<a:bodyPr>` defaults written explicitly on print master text bodies.
 *
 * Print masters are fixed rather than author-composed, so every consumer resolves the same
 * insets, wrap mode, and anchor instead of applying its own OOXML defaults.
 */
export const printMasterBodyPr =
  '<a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t"/>';

function groupShapeTree(shapes: string): string {
  return `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}`;
}

/**
 * Shared notes master for one deck.
 *
 * The master is intentionally fixed rather than author-composed: it supplies the slide-image and
 * body placeholders plus the notes text defaults, while the page's notes body carries the actual
 * rich-text content. Its theme relationship targets a notes-owned theme part with the deck theme
 * values, so the notes master never shares the slide master's theme part.
 */
function notesMasterXml(corners: string, headerFooter: string): string {
  const slideImage =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="1036800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr></p:sp>';
  const body =
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="1036800" y="4400550"/><a:ext cx="5486400" cy="5148450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>' +
    printMasterBodyPr +
    '<a:lstStyle/><a:p><a:endParaRPr lang="en-US" sz="1200"/></a:p></p:txBody></p:sp>';
  const notesStyle =
    '<p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle>';
  return xmlDocument(
    `<p:notesMaster xmlns:a="${drawingNamespace}" xmlns:r="${relationshipNamespace}" xmlns:p="${presentationNamespace}"><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${groupShapeTree(slideImage + body + corners)}</p:spTree></p:cSld>${colorMap}${headerFooter}${notesStyle}</p:notesMaster>`,
  );
}

/** One notes slide body placeholder containing the parsed notes rich text. */
export function notesSlideXml(textBody: string, corners: string): string {
  const slideImage =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>';
  const body = `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="3"/></p:nvPr></p:nvSpPr><p:spPr/>${textBody}</p:sp>`;
  return xmlDocument(
    `<p:notes xmlns:a="${drawingNamespace}" xmlns:r="${relationshipNamespace}" xmlns:p="${presentationNamespace}"><p:cSld><p:spTree>${groupShapeTree(slideImage + body + corners)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`,
  );
}

function handoutMasterXml(corners: string, headerFooter: string): string {
  return xmlDocument(
    `<p:handoutMaster xmlns:a="${drawingNamespace}" xmlns:r="${relationshipNamespace}" xmlns:p="${presentationNamespace}"><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${groupShapeTree(corners)}</p:spTree></p:cSld>${colorMap}${headerFooter}</p:handoutMaster>`,
  );
}

/**
 * Both print masters require a distinct theme part, even when the theme values match the deck.
 * Deck configuration registers before page emitters so notes pages reuse the configured master.
 */
export function registerPrintMaster(
  emitContext: DeckEmitContext,
  theme: Theme,
  kind: "notes" | "handout",
  headerFooter: string,
  corners: string,
  renderSlideFragment?: ReturnType<
    DeckEmitContext["registerSharedPart"]
  >["renderSlideFragment"],
): ReturnType<DeckEmitContext["registerSharedPart"]> {
  const notes = kind === "notes";
  const themeKey = `${kind}-theme`;
  emitContext.registerSharedPart(themeKey, {
    part: { pathTemplate: themePathTemplate, contentType: themeContentType },
    content: () => themeXml(theme),
  });
  const master = notes ? "notesMaster" : "handoutMaster";
  return emitContext.registerSharedPart(`${kind}-master`, {
    part: {
      pathTemplate: notes
        ? notesMasterPathTemplate
        : "ppt/handoutMasters/handoutMaster{n}.xml",
      contentType: notes
        ? notesMasterContentType
        : "application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml",
    },
    presentationRelationshipType: `${relationshipNamespace}/${master}`,
    relationships: [
      {
        relationshipType: themeRelationshipType,
        target: { kind: "part", key: themeKey },
      },
    ],
    presentationElement: {
      position: notes ? "before-slides" : "after-notes-master",
      content: (relationshipId) =>
        `<p:${master}IdLst><p:${master}Id r:id="${xmlEscape(relationshipId)}"/></p:${master}IdLst>`,
    },
    content: () =>
      notes
        ? notesMasterXml(corners, headerFooter)
        : handoutMasterXml(corners, headerFooter),
    renderSlideFragment,
  });
}
