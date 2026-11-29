import { A_NS, P_NS } from "#/kernel/pptx-read/namespaces.ts";
import type { XmlElementCursor } from "#/kernel/pptx-read/xml-reader.ts";

import {
  directElementChild,
  isPlaceholderSpElement,
} from "./placeholder-import.ts";

type XmlElement = XmlElementCursor["element"];

const linePresetNames = new Set<string>([
  "line",
  "lineInv",
  "straightConnector1",
  "bentConnector2",
  "bentConnector3",
  "bentConnector4",
  "bentConnector5",
  "curvedConnector2",
  "curvedConnector3",
  "curvedConnector4",
  "curvedConnector5",
]);

const fillElementNames = new Set<string>([
  "solidFill",
  "gradFill",
  "blipFill",
  "pattFill",
  "grpFill",
]);

function hasTextBoxFlag(spElement: XmlElement): boolean {
  const nvSpPr = directElementChild(spElement, P_NS, "nvSpPr");
  if (nvSpPr === undefined) return false;
  const cNvSpPr = directElementChild(nvSpPr, P_NS, "cNvSpPr");
  if (cNvSpPr === undefined) return false;
  const txBox = cNvSpPr.getAttribute("txBox");
  return txBox === "1" || txBox === "true";
}

function hasEffectiveSpText(spElement: XmlElement): boolean {
  const txBody = directElementChild(spElement, P_NS, "txBody");
  if (txBody === undefined) return false;
  for (
    let child = txBody.firstChild;
    child !== null;
    child = child.nextSibling
  ) {
    if (child.nodeType !== 1) continue;
    const pEl = child as XmlElement;
    if (
      (pEl.namespaceURI ?? "") !== A_NS ||
      (pEl.localName ?? pEl.tagName) !== "p"
    ) {
      continue;
    }
    const pPr = directElementChild(pEl, A_NS, "pPr");
    if (pPr !== undefined) {
      if (
        directElementChild(pPr, A_NS, "buChar") !== undefined ||
        directElementChild(pPr, A_NS, "buAutoNum") !== undefined ||
        directElementChild(pPr, A_NS, "defRPr") !== undefined
      ) {
        return true;
      }
    }
    if (
      directElementChild(pEl, A_NS, "r") !== undefined ||
      directElementChild(pEl, A_NS, "fld") !== undefined ||
      directElementChild(pEl, A_NS, "br") !== undefined
    ) {
      return true;
    }
  }
  return false;
}

/**
 * Side-effect-free predicate matching `<p:sp>` elements that represent pure 1D lines or connectors
 * (no fill, no effective text, and a `line` / `lineInv` / `*Connector*` preset geometry).
 */
export function isLineNormalizedSpElement(cursor: XmlElementCursor): boolean {
  if (isPlaceholderSpElement(cursor)) return false;
  const spEl = cursor.element;
  if (hasTextBoxFlag(spEl)) return false;

  const spPr = directElementChild(spEl, P_NS, "spPr");
  if (spPr === undefined) return false;
  if (directElementChild(spPr, A_NS, "custGeom") !== undefined) return false;

  const prstGeom = directElementChild(spPr, A_NS, "prstGeom");
  if (prstGeom === undefined) return false;
  const prst = prstGeom.getAttribute("prst") ?? "";
  if (!linePresetNames.has(prst)) return false;

  for (let child = spPr.firstChild; child !== null; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const el = child as XmlElement;
    if (
      (el.namespaceURI ?? "") === A_NS &&
      fillElementNames.has(el.localName ?? el.tagName)
    ) {
      return false;
    }
  }

  const pStyle = directElementChild(spEl, P_NS, "style");
  if (pStyle !== undefined) {
    const fillRef = directElementChild(pStyle, A_NS, "fillRef");
    if (fillRef !== undefined) {
      const idx = fillRef.getAttribute("idx");
      if (idx !== null && idx !== "" && idx !== "0") {
        return false;
      }
    }
  }

  if (hasEffectiveSpText(spEl)) return false;
  return true;
}
