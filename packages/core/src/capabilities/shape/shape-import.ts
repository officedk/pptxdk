import { z } from "zod";

import {
  dateTimeFormatSchema,
  type DateTimeFormat,
} from "#/capabilities/shared/date-time.ts";
import {
  attachDeferredSlideLink,
  readNonVisualCommonProperties,
  consumeNonPlaceholderNvPr,
} from "#/capabilities/shared/identity.ts";
import { isLineNormalizedSpElement } from "#/capabilities/shared/line-match.ts";
import { isPlaceholderSpElement } from "#/capabilities/shared/placeholder-import.ts";
import {
  materializeDrawingParagraphStyle,
  readRichTextListStyles,
  resolveParagraphTextEffects,
} from "#/capabilities/shared/rich-text-import.ts";
import {
  createShapeNode,
  type ShapeDeclarationProps,
} from "#/capabilities/shared/shape-declaration.ts";
import {
  createParagraphNode,
  createDateTimeNode,
  createSlideNumberNode,
  createSpanNode,
  createSubNode,
  createSupNode,
  type ParagraphDeclarationProps,
  type SpanDeclarationProps,
} from "#/capabilities/shared/text-declaration.ts";
import type { ParagraphStyle } from "#/capabilities/shared/text-service.ts";
import {
  readEffectList,
  readSpPrVisuals,
} from "#/capabilities/shared/visual.ts";
import { type TextStyle } from "#/kernel/capability.ts";
import {
  cascadeDrawingParagraphProperties,
  readDrawingParagraphProperties,
  type DrawingParagraphProperties,
} from "#/kernel/pptx-read/drawing-list-import.ts";
import {
  A_NS,
  ooxmlBoolSchema,
  P_NS,
  readOoxmlBoxInsets,
  readOoxmlRunAttrStyles,
  readRunFillAndStroke,
  readRunFontSlots,
  XML_NS,
  type ImportDiagnostic,
  type ImportLocation,
  type BoxCoordinateMapper,
  type ShapeTreeImportContext,
  type ShapeTreeImportHandler,
  type ShapeTreeImportOutcome,
  type XmlElementCursor,
} from "#/kernel/pptx-read/index.ts";

const BodyPrAttrSchema = z.object({
  wrap: z.enum(["square", "none"]).optional(),
  rtlCol: ooxmlBoolSchema.optional(),
  anchor: z.enum(["t", "ctr", "b"]).optional(),
});

const anchorToVerticalAlign: Readonly<
  Record<"t" | "ctr" | "b", NonNullable<TextStyle["verticalAlign"]>>
> = {
  t: "top",
  ctr: "middle",
  b: "bottom",
};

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

type ParsedRunStyle = NonNullable<SpanDeclarationProps["style"]>;

function readShapeRunProperties(
  rPrCursor: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
  allowStyleClears = false,
): {
  readonly style: ParsedRunStyle;
  readonly inlineKind?: "sup" | "sub";
  readonly sizePt?: number;
} {
  const attrStyles = readOoxmlRunAttrStyles({
    rPrCursor,
    location,
    diagnostics,
    allowBaseline: true,
    allowNoneTextDecoration: allowStyleClears,
    diagnoseUnsupportedEnums: true,
  });

  const { color, textStroke } = readRunFillAndStroke(
    rPrCursor,
    location,
    diagnostics,
  );

  const effectLst = rPrCursor.child(A_NS, "effectLst");
  const effects =
    effectLst === undefined
      ? {}
      : readEffectList(effectLst, location, diagnostics);

  const textShadow =
    effects.boxShadow ??
    (allowStyleClears && effectLst?.element.children.length === 0
      ? "none"
      : undefined);

  const { fontFamily, eastAsianFontFamily } = readRunFontSlots(rPrCursor);

  return {
    style: {
      ...(fontFamily === undefined ? {} : { fontFamily }),
      ...(eastAsianFontFamily === undefined ? {} : { eastAsianFontFamily }),
      ...(attrStyles.fontSize === undefined
        ? {}
        : { fontSize: attrStyles.fontSize }),
      ...(attrStyles.fontWeight === undefined
        ? {}
        : { fontWeight: attrStyles.fontWeight }),
      ...(attrStyles.fontStyle === undefined
        ? {}
        : { fontStyle: attrStyles.fontStyle }),
      ...(color === undefined ? {} : { color }),
      ...(textStroke === undefined ? {} : { textStroke }),
      ...(attrStyles.letterSpacing === undefined
        ? {}
        : { letterSpacing: attrStyles.letterSpacing }),
      ...(attrStyles.textTransform === undefined
        ? {}
        : { textTransform: attrStyles.textTransform }),
      ...(attrStyles.textDecoration === undefined
        ? {}
        : { textDecoration: attrStyles.textDecoration }),
      ...(textShadow === undefined ? {} : { textShadow }),
      ...(attrStyles.lang === undefined ? {} : { lang: attrStyles.lang }),
      ...(attrStyles.baselineShift === undefined
        ? {}
        : { baselineShift: attrStyles.baselineShift }),
    },
    ...(attrStyles.sizePt === undefined ? {} : { sizePt: attrStyles.sizePt }),
    ...(attrStyles.inlineKind === undefined
      ? {}
      : { inlineKind: attrStyles.inlineKind }),
  };
}

type ImportedShapeRun = { readonly sizePt?: number } & (
  | {
      readonly kind: "text" | "sup" | "sub";
      readonly text: string;
      readonly style: ParsedRunStyle;
    }
  | { readonly kind: "slidenum"; readonly style: ParsedRunStyle }
  | {
      readonly kind: "date-time";
      readonly format: DateTimeFormat;
      readonly style: ParsedRunStyle;
    }
);

type ImportedShapeParagraph = {
  readonly runs: readonly ImportedShapeRun[];
  readonly style: ParagraphStyle;
  readonly hasDefaultRun?: boolean;
};

function readShapeParagraph(
  pCursor: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
  listStyles: readonly DrawingParagraphProperties[] | undefined,
): ImportedShapeParagraph {
  const pPr = pCursor.child(A_NS, "pPr");
  let defaultRun: Omit<ParsedRunStyle, "baselineShift"> | undefined;
  const local =
    pPr === undefined
      ? undefined
      : readDrawingParagraphProperties(pPr, location, diagnostics, (cursor) => {
          const { baselineShift: _baselineShift, ...style } =
            readShapeRunProperties(
              cursor,
              location,
              diagnostics,
              listStyles !== undefined,
            ).style;
          defaultRun = style;
          return style;
        });
  const level = local?.level ?? 0;
  const inherited = listStyles?.[level];
  const effective = cascadeDrawingParagraphProperties(inherited, local, level);
  const materializeListStyle =
    inherited !== undefined &&
    (Object.keys(inherited.style).length > 0 ||
      inherited.buNone ||
      inherited.spacingAfterPercent !== undefined);

  let endRun: ReturnType<typeof readShapeRunProperties> | undefined;
  const readRun = (cursor: XmlElementCursor) => {
    const rPr = cursor.child(A_NS, "rPr");
    return rPr === undefined
      ? { style: {} }
      : readShapeRunProperties(
          rPr,
          location,
          diagnostics,
          materializeListStyle,
        );
  };
  const runs: ImportedShapeRun[] = [];
  for (const child of pCursor.remainingElementChildren()) {
    if (child.namespaceUri === A_NS && child.localName === "r") {
      const parsedRPr = readRun(child);
      const t = child.child(A_NS, "t");
      if (t !== undefined) {
        t.consumeAttr("space", XML_NS);
        runs.push({
          kind: parsedRPr.inlineKind ?? "text",
          text: t.textContent,
          style: parsedRPr.style,
          ...(parsedRPr.sizePt === undefined
            ? {}
            : { sizePt: parsedRPr.sizePt }),
        });
      }
      continue;
    }
    if (child.namespaceUri === A_NS && child.localName === "fld") {
      child.consumeAttr("id");
      const fieldType = child.attr("type");
      const parsedRPr = readRun(child);
      const t = child.child(A_NS, "t");
      if (t !== undefined) {
        t.consumeAttr("space", XML_NS);
      }
      const format = dateTimeFormatSchema.safeParse(fieldType);
      if (fieldType === "slidenum" || format.success) {
        const fieldStyle: ParsedRunStyle =
          parsedRPr.inlineKind === undefined
            ? parsedRPr.style
            : {
                ...parsedRPr.style,
                baselineShift: parsedRPr.inlineKind === "sup" ? "30%" : "-25%",
              };
        runs.push({
          ...(format.success
            ? { kind: "date-time" as const, format: format.data }
            : { kind: "slidenum" as const }),
          style: fieldStyle,
          ...(parsedRPr.sizePt === undefined
            ? {}
            : { sizePt: parsedRPr.sizePt }),
        });
      } else {
        diagnostics.push({
          code: "unsupported-mechanism",
          category: "unsupported",
          disposition: "omitted",
          location: { ...location, xpath: child.xpath },
          namespaceUri: A_NS,
          localName: "fld",
          mechanismHint: `field:${fieldType ?? "unknown"}`,
        });
        if (t !== undefined) {
          runs.push({
            kind: parsedRPr.inlineKind ?? "text",
            text: t.textContent,
            style: parsedRPr.style,
            ...(parsedRPr.sizePt === undefined
              ? {}
              : { sizePt: parsedRPr.sizePt }),
          });
        }
      }
      continue;
    }
    if (child.namespaceUri === A_NS && child.localName === "br") {
      const parsedRPr = readRun(child);
      runs.push({
        kind: parsedRPr.inlineKind ?? "text",
        text: "\n",
        style: parsedRPr.style,
        ...(parsedRPr.sizePt === undefined ? {} : { sizePt: parsedRPr.sizePt }),
      });
      continue;
    }
    if (child.namespaceUri === A_NS && child.localName === "endParaRPr") {
      endRun = readShapeRunProperties(
        child,
        location,
        diagnostics,
        materializeListStyle,
      );
      continue;
    }
    diagnostics.push({
      code: "unconsumed-xml",
      category: "unsupported",
      disposition: "omitted",
      kind: "element",
      location: { ...location, xpath: child.xpath },
      namespaceUri: child.namespaceUri,
      localName: child.localName,
    });
  }

  const effectiveStyle = materializeDrawingParagraphStyle(
    effective,
    location,
    diagnostics,
    runs.find((run) => run.sizePt !== undefined)?.sizePt ?? endRun?.sizePt,
  );
  const { align, lineHeight, spacingAfter, list, marginLeft, indent } =
    effectiveStyle;
  const { baselineShift: _endBaselineShift, ...endStyle } = endRun?.style ?? {};
  const style: ParagraphStyle = materializeListStyle
    ? { ...effectiveStyle, ...(runs.length === 0 ? endStyle : {}) }
    : {
        ...(runs.length === 0 && list === undefined
          ? defaultRun
          : resolveParagraphTextEffects(undefined, defaultRun, runs)),
        ...(align === undefined ? {} : { align }),
        ...(lineHeight === undefined ? {} : { lineHeight }),
        ...(spacingAfter === undefined ? {} : { spacingAfter }),
        ...(list === undefined ? {} : { list }),
        ...(marginLeft === undefined ? {} : { marginLeft }),
        ...(indent === undefined ? {} : { indent }),
      };

  return {
    runs,
    style,
    ...(defaultRun === undefined ? {} : { hasDefaultRun: true }),
  };
}

function readShapeTxBody(
  txBodyCursor: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): {
  readonly paddingTop?: number;
  readonly paddingRight?: number;
  readonly paddingBottom?: number;
  readonly paddingLeft?: number;
  readonly verticalAlign?: NonNullable<TextStyle["verticalAlign"]>;
  readonly textWrap?: NonNullable<TextStyle["textWrap"]>;
  readonly paragraphs: readonly ImportedShapeParagraph[];
} {
  let paddingTop: number | undefined;
  let paddingRight: number | undefined;
  let paddingBottom: number | undefined;
  let paddingLeft: number | undefined;
  let verticalAlign: NonNullable<TextStyle["verticalAlign"]> | undefined;
  let textWrap: NonNullable<TextStyle["textWrap"]> | undefined;

  const bodyPr = txBodyCursor.child(A_NS, "bodyPr");
  if (bodyPr !== undefined) {
    const rawBodyPr = bodyPr.attrsObject([
      "wrap",
      "rtlCol",
      "lIns",
      "tIns",
      "rIns",
      "bIns",
      "anchor",
    ]);
    const parsedBodyPr = BodyPrAttrSchema.safeParse(rawBodyPr);
    if (!parsedBodyPr.success) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { ...location, xpath: bodyPr.xpath },
        attributeOrElement: "a:bodyPr",
        rawValue: JSON.stringify(rawBodyPr),
      });
    } else {
      const b = parsedBodyPr.data;
      if (b.wrap === "none") textWrap = "nowrap";
      else if (b.wrap === "square") textWrap = "normal";
      if (b.anchor !== undefined) {
        verticalAlign = anchorToVerticalAlign[b.anchor];
      }
    }
    const insets = readOoxmlBoxInsets({
      rawAttrs: rawBodyPr,
      attrNames: {
        left: "lIns",
        top: "tIns",
        right: "rIns",
        bottom: "bIns",
      },
      elementXpath: bodyPr.xpath,
      location,
      diagnostics,
    });
    paddingLeft = insets.paddingLeft;
    paddingTop = insets.paddingTop;
    paddingRight = insets.paddingRight;
    paddingBottom = insets.paddingBottom;
    bodyPr.ignoreEmptyChild(A_NS, "noAutofit");
    bodyPr.ignoreEmptyChild(A_NS, "spAutoFit");
  }

  const listStyles = readRichTextListStyles(
    txBodyCursor,
    location,
    diagnostics,
  );

  const paragraphs = txBodyCursor
    .children(A_NS, "p")
    .map((pCursor) =>
      readShapeParagraph(pCursor, location, diagnostics, listStyles),
    );

  return {
    ...(paddingTop === undefined ? {} : { paddingTop }),
    ...(paddingRight === undefined ? {} : { paddingRight }),
    ...(paddingBottom === undefined ? {} : { paddingBottom }),
    ...(paddingLeft === undefined ? {} : { paddingLeft }),
    ...(verticalAlign === undefined ? {} : { verticalAlign }),
    ...(textWrap === undefined ? {} : { textWrap }),
    paragraphs,
  };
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

  const location: ImportLocation = {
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
      : readShapeTxBody(txBody, location, diagnostics);

  const singleParagraph =
    importedText !== undefined && importedText.paragraphs.length === 1
      ? importedText.paragraphs[0]
      : undefined;
  // Shape styles cannot express paragraph-only list and indentation properties.
  const canFlattenParagraph =
    singleParagraph !== undefined &&
    singleParagraph.style.list === undefined &&
    singleParagraph.style.marginLeft === undefined &&
    singleParagraph.style.indent === undefined;
  const isSingleEmptyParagraph =
    canFlattenParagraph && singleParagraph.runs.length === 0;
  const singlePlainRun =
    canFlattenParagraph &&
    singleParagraph.runs.length === 1 &&
    singleParagraph.runs[0]!.kind === "text" &&
    singleParagraph.runs[0]!.style.baselineShift === undefined
      ? singleParagraph.runs[0]!
      : undefined;
  const hasStyledEmptyParagraph =
    isSingleEmptyParagraph &&
    (singleParagraph.hasDefaultRun ||
      Object.keys(singleParagraph.style).length > 0);
  const hasEffectiveText =
    (singlePlainRun !== undefined && singlePlainRun.text !== "") ||
    (importedText !== undefined &&
      singlePlainRun === undefined &&
      !isSingleEmptyParagraph &&
      importedText.paragraphs.length > 0);
  const hasEffectiveTextBody = hasEffectiveText || hasStyledEmptyParagraph;
  const emptyParagraphTextStyle = hasStyledEmptyParagraph
    ? singleParagraph.style
    : undefined;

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

  const singlePlainTextStyle: Omit<ParagraphStyle, "list"> | undefined =
    hasEffectiveText &&
    singlePlainRun !== undefined &&
    singleParagraph !== undefined
      ? (() => {
          const { list: _list, ...restPStyle } = singleParagraph.style;
          const { baselineShift: _baselineShift, ...restRunStyle } =
            singlePlainRun.style;
          return {
            ...restPStyle,
            ...restRunStyle,
          };
        })()
      : undefined;

  const shapeStyle: NonNullable<ShapeDeclarationProps["style"]> = {
    position: "absolute",
    left: mappedBox.x,
    top: mappedBox.y,
    width: mappedBox.width,
    height: mappedBox.height,
    ...effectiveVisualStyle,
    ...(hasEffectiveTextBody && importedText?.paddingTop !== undefined
      ? { paddingTop: importedText.paddingTop }
      : {}),
    ...(hasEffectiveTextBody && importedText?.paddingRight !== undefined
      ? { paddingRight: importedText.paddingRight }
      : {}),
    ...(hasEffectiveTextBody && importedText?.paddingBottom !== undefined
      ? { paddingBottom: importedText.paddingBottom }
      : {}),
    ...(hasEffectiveTextBody && importedText?.paddingLeft !== undefined
      ? { paddingLeft: importedText.paddingLeft }
      : {}),
    ...(hasEffectiveTextBody && importedText?.verticalAlign !== undefined
      ? { verticalAlign: importedText.verticalAlign }
      : {}),
    ...(hasEffectiveTextBody && importedText?.textWrap !== undefined
      ? { textWrap: importedText.textWrap }
      : {}),
    ...singlePlainTextStyle,
    ...emptyParagraphTextStyle,
  };

  const props: ShapeDeclarationProps = {
    ...(objectName === undefined ? {} : { name: objectName }),
    ...(link === undefined ? {} : { link }),
    ...(visuals.geometry === undefined ? {} : { geometry: visuals.geometry }),
    style: shapeStyle,
  };

  const node = createShapeNode(props);
  if (hasStyledEmptyParagraph) {
    node.content("");
  } else if (hasEffectiveText && singlePlainRun !== undefined) {
    node.content(singlePlainRun.text);
  } else if (
    hasEffectiveText &&
    importedText !== undefined &&
    singlePlainRun === undefined &&
    importedText.paragraphs.length > 0
  ) {
    const paragraphNodes = importedText.paragraphs.map((para) => {
      const pProps: ParagraphDeclarationProps =
        Object.keys(para.style).length === 0 ? {} : { style: para.style };
      const pNode = createParagraphNode(pProps);
      if (
        para.runs.length === 1 &&
        para.runs[0]!.kind === "text" &&
        Object.keys(para.runs[0]!.style).length === 0
      ) {
        pNode.content(para.runs[0]!.text);
      } else {
        pNode.content(
          ...para.runs.map((run) => {
            const runProps =
              Object.keys(run.style).length === 0 ? {} : { style: run.style };
            if (run.kind === "slidenum") {
              return createSlideNumberNode(runProps);
            }
            if (run.kind === "date-time") {
              return createDateTimeNode({ ...runProps, format: run.format });
            }
            if (run.kind === "sup") {
              return createSupNode(runProps).content(run.text);
            }
            if (run.kind === "sub") {
              return createSubNode(runProps).content(run.text);
            }
            return Object.keys(run.style).length === 0
              ? run.text
              : createSpanNode({ style: run.style }).content(run.text);
          }),
        );
      }
      return pNode;
    });
    node.content(...paragraphNodes);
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
