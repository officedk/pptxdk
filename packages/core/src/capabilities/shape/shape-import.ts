import {
  attachDeferredSlideLink,
  readNonVisualCommonProperties,
  consumeNonPlaceholderNvPr,
} from "#/capabilities/shared/identity.ts";
import { isLineNormalizedSpElement } from "#/capabilities/shared/line-match.ts";
import { isPlaceholderSpElement } from "#/capabilities/shared/placeholder-import.ts";
import {
  populateRichTextNode,
  promoteSingleParagraph,
  readRichTextBody,
} from "#/capabilities/shared/rich-text-import.ts";
import {
  createShapeNode,
  type ShapeDeclarationProps,
} from "#/capabilities/shared/shape-declaration.ts";
import { readSpPrVisuals } from "#/capabilities/shared/visual.ts";
import {
  A_NS,
  P_NS,
  type ImportDiagnostic,
  type BoxCoordinateMapper,
  type ShapeTreeImportContext,
  type ShapeTreeImportHandler,
  type ShapeTreeImportOutcome,
  type XmlElementCursor,
} from "#/kernel/pptx-read/index.ts";

type XmlElement = XmlElementCursor["element"];

function directElementChild(
  parent: XmlElement,
  namespaceUri: string,
  localName: string,
): XmlElement | undefined {
  for (
    let child = parent.firstChild;
    child !== null;
    child = child.nextSibling
  ) {
    if (child.nodeType !== 1) continue;
    const el = child as XmlElement;
    if (
      (el.namespaceURI ?? "") === namespaceUri &&
      (el.localName ?? el.tagName) === localName
    ) {
      return el;
    }
  }
  return undefined;
}

function isTextBoxSpElement(cursor: XmlElementCursor): boolean {
  const nvSpPr = directElementChild(cursor.element, P_NS, "nvSpPr");
  if (nvSpPr === undefined) return false;
  const cNvSpPr = directElementChild(nvSpPr, P_NS, "cNvSpPr");
  if (cNvSpPr === undefined) return false;
  const txBox = cNvSpPr.getAttribute("txBox");
  return txBox === "1" || txBox === "true";
}

function isCustomGeomSpElement(cursor: XmlElementCursor): boolean {
  const spPr = directElementChild(cursor.element, P_NS, "spPr");
  if (spPr === undefined) return false;
  return directElementChild(spPr, A_NS, "custGeom") !== undefined;
}

/** Side-effect-free predicate matching non-textbox preset shapes (`<p:sp>` without `txBox="1"`, `<p:ph>`, `<a:custGeom>`, or normalized 1D lines). */
export function isPresetShapeSpElement(cursor: XmlElementCursor): boolean {
  return (
    !isPlaceholderSpElement(cursor) &&
    !isTextBoxSpElement(cursor) &&
    !isCustomGeomSpElement(cursor) &&
    !isLineNormalizedSpElement(cursor)
  );
}

/** Side-effect-free predicate matching non-textbox custom-geometry shapes (`<p:sp>` without `<p:ph>` and with `<a:custGeom>`). */
export function isCustomGeometryShapeSpElement(
  cursor: XmlElementCursor,
): boolean {
  return (
    !isPlaceholderSpElement(cursor) &&
    !isTextBoxSpElement(cursor) &&
    isCustomGeomSpElement(cursor)
  );
}

/**
 * Reads a Transitional `<p:sp>` native shape (preset or custom geometry, fills, borders, effects,
 * transforms, hyperlink, and optional rich text body) into an editable `ShapeNode`.
 */
export function readShapeSp(
  context: ShapeTreeImportContext,
  mapBox?: BoxCoordinateMapper,
): ShapeTreeImportOutcome {
  const { cursor, part, slideIndex, package: pkg } = context;
  const diagnostics: ImportDiagnostic[] = [];

  const nvSpPr = cursor.child(P_NS, "nvSpPr");
  if (nvSpPr === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part, xpath: cursor.xpath, slideIndex },
    });
    return { diagnostics };
  }

  const cNvPr = nvSpPr.child(P_NS, "cNvPr");
  const { objectId, objectName, link, deferredSlideLink } =
    readNonVisualCommonProperties(cNvPr, context, diagnostics);

  const cNvSpPr = nvSpPr.child(P_NS, "cNvSpPr");
  if (cNvSpPr !== undefined) {
    cNvSpPr.consumeAttr("txBox");
  }
  consumeNonPlaceholderNvPr(nvSpPr);

  const location = {
    part,
    slideIndex,
    ...(objectId === undefined ? {} : { objectId }),
    ...(objectName === undefined ? {} : { objectName }),
  };

  const spPr = cursor.child(P_NS, "spPr");
  if (spPr === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...location, xpath: cursor.xpath },
    });
    return { diagnostics };
  }

  const visuals = readSpPrVisuals(spPr, pkg, location, diagnostics);
  if (visuals === undefined) {
    return { diagnostics };
  }

  const mappedBox = mapBox
    ? mapBox({
        x: visuals.transform.x,
        y: visuals.transform.y,
        width: visuals.transform.width,
        height: visuals.transform.height,
      })
    : {
        x: visuals.transform.x,
        y: visuals.transform.y,
        width: visuals.transform.width,
        height: visuals.transform.height,
      };

  const txBody = cursor.child(P_NS, "txBody");
  const importedText =
    txBody === undefined
      ? undefined
      : readRichTextBody(txBody, location, diagnostics, "shape");
  const paragraphs = importedText?.importedParagraphs ?? [];
  const promoted = promoteSingleParagraph(paragraphs);
  // An empty text body can retain its insets for future edits without creating a text run.
  const hasTextBody =
    promoted === undefined
      ? paragraphs.length > 0
      : promoted.text === undefined
        ? paragraphs[0]?.hasTextDefaults === true
        : promoted.text !== "";

  const { border: rawBorder, ...restVisualStyle } = visuals.style;
  if (visuals.borderArrows !== undefined) {
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location,
      namespaceUri: A_NS,
      localName:
        visuals.borderArrows.startArrow !== undefined ? "headEnd" : "tailEnd",
      mechanismHint: "shape-line-arrow",
    });
  }
  const effectiveVisualStyle =
    rawBorder === "none" ? restVisualStyle : visuals.style;

  const {
    textWrap: _textWrap,
    verticalAlign: _verticalAlign,
    ...insets
  } = importedText?.boxStyle ?? {};
  const shapeStyle: NonNullable<ShapeDeclarationProps["style"]> = {
    position: "absolute",
    left: mappedBox.x,
    top: mappedBox.y,
    width: mappedBox.width,
    height: mappedBox.height,
    ...effectiveVisualStyle,
    ...(hasTextBody ? importedText?.boxStyle : insets),
    ...(hasTextBody ? promoted?.style : {}),
  };

  const props: ShapeDeclarationProps = {
    ...(objectName === undefined ? {} : { name: objectName }),
    ...(link === undefined ? {} : { link }),
    ...(visuals.geometry === undefined ? {} : { geometry: visuals.geometry }),
    style: shapeStyle,
  };

  const node = createShapeNode(props);
  if (hasTextBody) {
    if (promoted === undefined) populateRichTextNode(node, paragraphs);
    else node.content(promoted.text ?? "");
  }

  attachDeferredSlideLink(node, deferredSlideLink, context);
  return { node, diagnostics };
}

export const presetShapeImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "sp",
  matches: isPresetShapeSpElement,
  read: (context) => readShapeSp(context, context.mapBox),
  // Group shape fallback reads preset and custom geometry, including recovered placeholders.
  groupMember: (cursor) =>
    !(isTextBoxSpElement(cursor) && !isPlaceholderSpElement(cursor)) &&
    !isLineNormalizedSpElement(cursor),
};

export const customGeometryShapeImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "sp",
  matches: isCustomGeometryShapeSpElement,
  read: (context) => readShapeSp(context, context.mapBox),
};
