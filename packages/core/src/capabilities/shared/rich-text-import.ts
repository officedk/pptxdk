import { z } from "zod";

import {
  dateTimeFormatSchema,
  type DateTimeFormat,
} from "#/capabilities/shared/date-time.ts";
import { type ParagraphStyle } from "#/capabilities/shared/text-schemas.ts";
import {
  schemeColorNameSchema,
  type ColorValue,
  type HexColor,
  type NativeColorSlot,
  type SchemeColorName,
  type Shadow,
  type TextStyle,
} from "#/kernel/capability.ts";
import type { CommonNode } from "#/kernel/document.ts";
import {
  cascadeDrawingParagraphProperties,
  readDrawingListStyles,
  readDrawingParagraphProperties,
  type DrawingParagraphProperties,
} from "#/kernel/pptx-read/drawing-list-import.ts";
import {
  A_NS,
  hexRgb6Schema,
  ooxmlBoolSchema,
  ooxmlIntSchema,
  ooxmlNonNegativeIntSchema,
  ooxmlWritableExtentEmuSchema,
  readOoxmlBoxInsets,
  readOoxmlRunAttrStyles,
  readRunFillAndStroke,
  readRunFontSlots,
  XML_NS,
  emuToPx,
  type ImportDiagnostic,
  type ImportLocation,
  type TextInlineImportContext,
  type TextInlineImportHandler,
  type XmlElementCursor,
} from "#/kernel/pptx-read/index.ts";
import { isTextGradient } from "#/kernel/theme.ts";

import {
  createParagraphNode,
  createDateTimeNode,
  createSlideNumberNode,
  createSpanNode,
  createSubNode,
  createSupNode,
  type SpanDeclarationProps,
  type TextDeclarationProps,
} from "./text-declaration.ts";

const BodyPrFragmentSchema = z.object({
  wrap: z.enum(["square", "none"]).optional(),
  rtlCol: ooxmlBoolSchema.optional(),
  anchor: z.enum(["t", "ctr", "b"]).optional(),
  anchorCtr: ooxmlBoolSchema.optional(),
  spcFirstLastPara: ooxmlBoolSchema.optional(),
  numCol: z.string().optional(),
  spcCol: z.string().optional(),
});

const TextFieldXmlSchema = z.object({
  id: z.string().min(1),
  type: z.string().min(1),
});

const PercentModifierSchema = z.object({
  val: ooxmlNonNegativeIntSchema,
});

const SrgbColorSchema = z.object({
  val: hexRgb6Schema,
});

const SchemeColorSchema = z.object({
  val: schemeColorNameSchema,
});

const anchorToVerticalAlign: Readonly<
  Record<"t" | "ctr" | "b", NonNullable<TextStyle["verticalAlign"]>>
> = {
  t: "top",
  ctr: "middle",
  b: "bottom",
};

// Metadata placeholders (`dt`, `ftr`, `sldNum`) are owned by `footerPlaceholderShapeImportHandler`.

function readColorModifier(
  colorCursor: XmlElementCursor,
  localName: "alpha" | "lumMod" | "lumOff",
): number | undefined {
  const mod = colorCursor.child(A_NS, localName);
  if (mod === undefined) return undefined;
  const parsed = PercentModifierSchema.safeParse(mod.attrsObject(["val"]));
  return parsed.success ? parsed.data.val / 100_000 : undefined;
}

export function readColorElement(
  containerCursor: XmlElementCursor,
  part: string,
  slideIndex: number | undefined,
  diagnostics: ImportDiagnostic[],
): ColorValue | undefined {
  const srgb = containerCursor.child(A_NS, "srgbClr");
  const scheme =
    srgb === undefined ? containerCursor.child(A_NS, "schemeClr") : undefined;
  const colorCursor = srgb ?? scheme;
  if (colorCursor === undefined) return undefined;

  let baseString: HexColor | undefined;
  let schemeSlot: SchemeColorName | undefined;

  if (srgb !== undefined) {
    const raw = srgb.attrsObject(["val"]);
    const parsed = SrgbColorSchema.safeParse(raw);
    if (!parsed.success) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part, xpath: srgb.xpath, slideIndex },
        attributeOrElement: "a:srgbClr/@val",
        rawValue: raw["val"] ?? "",
      });
      return undefined;
    }
    baseString = `#${parsed.data.val.toUpperCase()}`;
  } else if (scheme !== undefined) {
    const raw = scheme.attrsObject(["val"]);
    const parsed = SchemeColorSchema.safeParse(raw);
    if (!parsed.success) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part, xpath: scheme.xpath, slideIndex },
        attributeOrElement: "a:schemeClr/@val",
        rawValue: raw["val"] ?? "",
      });
      return undefined;
    }
    schemeSlot = parsed.data.val;
  }

  const lumMod = readColorModifier(colorCursor, "lumMod");
  const lumOff = readColorModifier(colorCursor, "lumOff");
  const alpha = readColorModifier(colorCursor, "alpha");

  const baseColor: ColorValue | undefined =
    schemeSlot !== undefined && lumMod !== undefined
      ? {
          slot: schemeSlot,
          lumMod: Math.min(1, lumMod),
          ...(lumOff === undefined ? {} : { lumOff: Math.min(1, lumOff) }),
        }
      : (schemeSlot ?? baseString);

  if (baseColor === undefined) return undefined;
  if (alpha !== undefined) {
    return { color: baseColor, alpha: Math.min(1, alpha) };
  }
  return baseColor;
}

export type ParsedRunStyle = NonNullable<SpanDeclarationProps["style"]>;

type TextEffects = Pick<ParsedRunStyle, "color" | "textStroke">;

/** Preserves placeholder body fills and strokes without materializing master-dependent styles. */
function readPlaceholderListTextEffects(
  body: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): readonly TextEffects[] | undefined {
  if (body.ignoreEmptyChild(A_NS, "lstStyle")) return undefined;
  const list = body.child(A_NS, "lstStyle");
  if (list === undefined) return undefined;
  const readEffects = (name: string): TextEffects => {
    const properties = list.child(A_NS, name)?.child(A_NS, "defRPr");
    if (properties === undefined) return {};
    return readRunFillAndStroke(properties, location, diagnostics);
  };
  const defaults = readEffects("defPPr");
  return Array.from({ length: 9 }, (_, level) => ({
    ...defaults,
    ...readEffects(`lvl${level + 1}pPr`),
  }));
}

/** Folds inherited text effects into paragraph style while leaving each run's override intact. */
export function resolveParagraphTextEffects(
  inherited: TextEffects | undefined,
  local: TextEffects | undefined,
  runs: readonly { readonly style: TextEffects }[],
): TextEffects {
  const color = local?.color ?? inherited?.color;
  const textStroke = local?.textStroke ?? inherited?.textStroke;
  return {
    // Office writes a default solid fill even for empty paragraphs and fully styled runs.
    ...(color !== undefined &&
    (isTextGradient(color) || runs.some((run) => run.style.color === undefined))
      ? { color }
      : {}),
    ...(textStroke === undefined ? {} : { textStroke }),
  };
}

function readRunProperties(
  rPrCursor: XmlElementCursor,
  part: string,
  slideIndex: number | undefined,
  diagnostics: ImportDiagnostic[],
  allowShadowNone = false,
): {
  readonly style: ParsedRunStyle;
  readonly sizePt?: number;
  readonly inlineKind?: "sup" | "sub";
} {
  const attrStyles = readOoxmlRunAttrStyles({
    rPrCursor,
    location: { part, slideIndex },
    diagnostics,
    allowBaseline: true,
    allowNoneTextDecoration: true,
    diagnoseUnsupportedEnums: true,
  });

  const { color, textStroke } = readRunFillAndStroke(
    rPrCursor,
    { part, slideIndex },
    diagnostics,
    (solidFill) => readColorElement(solidFill, part, slideIndex, diagnostics),
  );
  const textShadow = readOuterShadow(
    rPrCursor,
    part,
    slideIndex,
    diagnostics,
    allowShadowNone,
  );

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
      ...(textStroke === undefined ? {} : { textStroke }),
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

/**
 * Import handler for `<a:fld type="slidenum">` inline text fields (`text-field-slidenum`).
 */
export const textFieldSlideNumImportHandler: TextInlineImportHandler = {
  target: "text-inline",
  localName: "fld",
  matches(cursor: XmlElementCursor): boolean {
    return cursor.element.getAttribute("type") === "slidenum";
  },
  read(context: TextInlineImportContext) {
    const { cursor, part, slideIndex } = context;
    const diagnostics: ImportDiagnostic[] = [];
    const rawField = cursor.attrsObject(["id", "type"]);
    const parsedField = TextFieldXmlSchema.safeParse(rawField);
    const rPrCursor = cursor.child(A_NS, "rPr");
    cursor.ignoreEmptyChild(A_NS, "pPr");
    const tCursor = cursor.child(A_NS, "t");
    if (tCursor !== undefined) {
      tCursor.consumeAttr("space", XML_NS);
    }
    const fallbackText = tCursor?.textContent ?? "";

    if (!parsedField.success) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part, xpath: cursor.xpath, slideIndex },
        attributeOrElement: "a:fld",
        rawValue: JSON.stringify(rawField),
      });
      return {
        kind: "unsupported",
        fieldType: rawField["type"] ?? "",
        ...(rPrCursor === undefined ? {} : { rPrCursor }),
        fallbackText,
        diagnostics,
      };
    }

    const dateTime = dateTimeFormatSchema.safeParse(parsedField.data.type);
    if (parsedField.data.type !== "slidenum" && !dateTime.success) {
      diagnostics.push({
        code: "unsupported-mechanism",
        category: "unsupported",
        disposition: "omitted",
        location: { part, xpath: cursor.xpath, slideIndex },
        namespaceUri: cursor.namespaceUri,
        localName: cursor.localName,
        mechanismHint: `text-field:${parsedField.data.type}`,
      });
      return {
        kind: "unsupported",
        fieldType: parsedField.data.type,
        ...(rPrCursor === undefined ? {} : { rPrCursor }),
        fallbackText,
        diagnostics,
      };
    }

    return {
      ...(dateTime.success
        ? { kind: "date-time" as const, fieldType: dateTime.data }
        : { kind: "slide-number" as const, fieldType: "slidenum" as const }),
      ...(rPrCursor === undefined ? {} : { rPrCursor }),
      fallbackText,
      diagnostics,
    };
  },
};

/** Import handler for the native date/time field mechanism. */
export const textFieldDateTimeImportHandler: TextInlineImportHandler = {
  ...textFieldSlideNumImportHandler,
  matches(cursor: XmlElementCursor): boolean {
    return dateTimeFormatSchema.safeParse(cursor.element.getAttribute("type"))
      .success;
  },
};

type ImportedRun =
  | {
      readonly kind: "text" | "sup" | "sub";
      readonly text: string;
      readonly style: ParsedRunStyle;
      readonly sizePt?: number;
    }
  | ({
      readonly style: ParsedRunStyle;
      readonly sizePt?: number;
    } & (
      | { readonly kind: "slide-number" }
      | { readonly kind: "date-time"; readonly format: DateTimeFormat }
    ));

export type ImportedParagraph = {
  readonly runs: readonly ImportedRun[];
  readonly style: ParagraphStyle;
  readonly level0?: number;
  readonly buNone?: boolean;
};

function readParagraph(
  pCursor: XmlElementCursor,
  part: string,
  slideIndex: number,
  diagnostics: ImportDiagnostic[],
  listStyles: readonly DrawingParagraphProperties[] | undefined,
  listTextEffects: readonly TextEffects[] | undefined,
  allowShadowNone = false,
): ImportedParagraph {
  const pPr = pCursor.child(A_NS, "pPr");
  const readShadowClear = allowShadowNone || listStyles !== undefined;

  const readDefaultRun = (cursor: XmlElementCursor) => {
    const { baselineShift: _baselineShift, ...style } = readRunProperties(
      cursor,
      part,
      slideIndex,
      diagnostics,
      readShadowClear,
    ).style;
    return style;
  };
  const location = { part, slideIndex };
  const local =
    pPr === undefined
      ? undefined
      : readDrawingParagraphProperties(
          pPr,
          location,
          diagnostics,
          readDefaultRun,
        );
  const lvl = local?.level;
  const inherited = listStyles?.[lvl ?? 0];
  const effective = cascadeDrawingParagraphProperties(
    inherited,
    local,
    lvl ?? 0,
  );
  const materializeListStyle =
    inherited !== undefined &&
    (Object.keys(inherited.style).length > 0 ||
      inherited.buNone ||
      inherited.spacingAfterPercent !== undefined);

  const runs: ImportedRun[] = [];
  let endPara: ReturnType<typeof readRunProperties> | undefined;

  for (const child of pCursor.remainingElementChildren()) {
    if (child.namespaceUri === A_NS && child.localName === "r") {
      const rPr = child.child(A_NS, "rPr");
      const parsedRPr =
        rPr === undefined
          ? { style: {} }
          : readRunProperties(
              rPr,
              part,
              slideIndex,
              diagnostics,
              readShadowClear,
            );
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
    if (child.namespaceUri === A_NS && child.localName === "br") {
      const rPr = child.child(A_NS, "rPr");
      const parsedRPr =
        rPr === undefined
          ? { style: {} }
          : readRunProperties(
              rPr,
              part,
              slideIndex,
              diagnostics,
              readShadowClear,
            );
      runs.push({
        kind: parsedRPr.inlineKind ?? "text",
        text: "\n",
        style: parsedRPr.style,
        ...(parsedRPr.sizePt === undefined ? {} : { sizePt: parsedRPr.sizePt }),
      });
      continue;
    }
    if (child.namespaceUri === A_NS && child.localName === "fld") {
      const outcome = textFieldSlideNumImportHandler.read({
        cursor: child,
        part,
        slideIndex,
      });
      diagnostics.push(...outcome.diagnostics);
      if (outcome.kind !== "unsupported") {
        const parsedRPr =
          outcome.rPrCursor === undefined
            ? { style: {} }
            : readRunProperties(
                outcome.rPrCursor,
                part,
                slideIndex,
                diagnostics,
                readShadowClear,
              );
        const fieldStyle: ParsedRunStyle =
          parsedRPr.inlineKind === undefined
            ? parsedRPr.style
            : {
                ...parsedRPr.style,
                baselineShift: parsedRPr.inlineKind === "sup" ? "30%" : "-25%",
              };
        runs.push({
          ...(outcome.kind === "date-time"
            ? { kind: "date-time" as const, format: outcome.fieldType }
            : { kind: "slide-number" as const }),
          style: fieldStyle,
          ...(parsedRPr.sizePt === undefined
            ? {}
            : { sizePt: parsedRPr.sizePt }),
        });
      }
      continue;
    }
    if (child.namespaceUri === A_NS && child.localName === "endParaRPr") {
      endPara = readRunProperties(
        child,
        part,
        slideIndex,
        diagnostics,
        readShadowClear,
      );
      continue;
    }
    // Any other child under `<a:p>` becomes an explicit unconsumed-xml item.
    diagnostics.push({
      code: "unconsumed-xml",
      category: "unsupported",
      disposition: "omitted",
      kind: "element",
      location: { part, xpath: child.xpath, slideIndex },
      namespaceUri: child.namespaceUri,
      localName: child.localName,
    });
  }

  const effectiveStyle = materializeDrawingParagraphStyle(
    effective,
    { ...location, xpath: pCursor.xpath },
    diagnostics,
    runs.find((run) => run.sizePt !== undefined)?.sizePt ?? endPara?.sizePt,
  );
  const { align, lineHeight, spacingAfter, list, marginLeft, indent } =
    effectiveStyle;

  const { baselineShift: _endBaselineShift, ...endStyle } =
    endPara?.style ?? {};
  const style: ParagraphStyle = {
    ...(materializeListStyle ||
    (!allowShadowNone &&
      runs.length === 0 &&
      Object.keys(local?.style ?? {}).length > 0)
      ? { ...effectiveStyle, ...(runs.length === 0 ? endStyle : {}) }
      : resolveParagraphTextEffects(
          listTextEffects?.[lvl ?? 0],
          local?.style,
          runs,
        )),
    ...(align === undefined ? {} : { align }),
    ...(lineHeight === undefined ? {} : { lineHeight }),
    ...(spacingAfter === undefined ? {} : { spacingAfter }),
    ...(list === undefined ? {} : { list }),
    ...(allowShadowNone || marginLeft === undefined ? {} : { marginLeft }),
    ...(allowShadowNone || indent === undefined ? {} : { indent }),
  };

  return {
    runs,
    style,
    ...(lvl === undefined ? {} : { level0: lvl }),
    ...(effective.buNone ? { buNone: true } : {}),
  };
}

/** Converts DrawingML percentage space-after using the effective text size. */
export function materializeDrawingParagraphStyle(
  effective: DrawingParagraphProperties,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
  sizePt: number | undefined,
): ParagraphStyle {
  const { spacingBefore: _spacingBefore, ...style } = effective.style;
  if (effective.spacingAfterPercent === undefined) return style;

  const { val, xpath } = effective.spacingAfterPercent;
  const baseFontPt =
    sizePt ??
    (typeof style.fontSize === "string"
      ? Number.parseFloat(style.fontSize)
      : 18);
  const spacingAfter = ((baseFontPt * val) / 100_000) * (4 / 3);
  if (Math.round(spacingAfter * 75) <= 158_400) {
    return { ...style, spacingAfter };
  }
  diagnostics.push({
    code: "invalid-xml-value",
    category: "corrupt-input",
    disposition: "omitted",
    location: { ...location, xpath },
    attributeOrElement: "a:spcPct/@val",
    rawValue: String(val),
  });
  return style;
}

/** Reads the body-local DrawingML hierarchy for an unbound rich text host. */
export function readRichTextListStyles(
  txBody: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): readonly DrawingParagraphProperties[] | undefined {
  return readDrawingListStyles(
    txBody.child(A_NS, "lstStyle"),
    location,
    diagnostics,
    (cursor) => {
      const { baselineShift: _baselineShift, ...style } = readRunProperties(
        cursor,
        location.part,
        location.slideIndex,
        diagnostics,
        true,
      ).style;
      return style;
    },
  );
}

export type ImportedRichTextBody = {
  readonly boxStyle: NonNullable<TextDeclarationProps["style"]>;
  readonly importedParagraphs: readonly ImportedParagraph[];
};

/**
 * Shared rich-text body reader for text boxes, shapes, table cells, and speaker notes.
 */
export function readRichTextBody(
  txBody: XmlElementCursor,
  part: string,
  slideIndex: number,
  diagnostics: ImportDiagnostic[],
  _clrMap?: Readonly<Record<string, NativeColorSlot>>,
  options?: { readonly allowShadowNone?: boolean },
): ImportedRichTextBody {
  let paddingTop: number | undefined;
  let paddingRight: number | undefined;
  let paddingBottom: number | undefined;
  let paddingLeft: number | undefined;
  let verticalAlign: NonNullable<TextStyle["verticalAlign"]> | undefined;
  let textWrap: NonNullable<TextStyle["textWrap"]> | undefined;

  const bodyPr = txBody.child(A_NS, "bodyPr");
  if (bodyPr !== undefined) {
    const rawBodyPr = bodyPr.attrsObject([
      "wrap",
      "rtlCol",
      "lIns",
      "tIns",
      "rIns",
      "bIns",
      "anchor",
      "anchorCtr",
      "spcFirstLastPara",
      "numCol",
      "spcCol",
    ]);
    const parsedBodyPr = BodyPrFragmentSchema.safeParse(rawBodyPr);
    if (!parsedBodyPr.success) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { part, xpath: bodyPr.xpath, slideIndex },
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
      location: { part, slideIndex },
      diagnostics,
    });
    paddingLeft = insets.paddingLeft;
    paddingTop = insets.paddingTop;
    paddingRight = insets.paddingRight;
    paddingBottom = insets.paddingBottom;
    bodyPr.ignoreEmptyChild(A_NS, "noAutofit");
    bodyPr.ignoreEmptyChild(A_NS, "spAutoFit");
    const normAutofit = bodyPr.child(A_NS, "normAutofit");
    normAutofit?.attrsObject(["fontScale", "lnSpcReduction"]);
  }

  const listTextEffects = options?.allowShadowNone
    ? readPlaceholderListTextEffects(txBody, { part, slideIndex }, diagnostics)
    : undefined;
  const listStyles = options?.allowShadowNone
    ? undefined
    : readRichTextListStyles(txBody, { part, slideIndex }, diagnostics);

  const importedParagraphs = txBody
    .children(A_NS, "p")
    .map((pCursor) =>
      readParagraph(
        pCursor,
        part,
        slideIndex,
        diagnostics,
        listStyles,
        listTextEffects,
        options?.allowShadowNone === true,
      ),
    );

  const boxStyle: NonNullable<TextDeclarationProps["style"]> = {
    ...(paddingTop === undefined ? {} : { paddingTop }),
    ...(paddingRight === undefined ? {} : { paddingRight }),
    ...(paddingBottom === undefined ? {} : { paddingBottom }),
    ...(paddingLeft === undefined ? {} : { paddingLeft }),
    ...(verticalAlign === undefined ? {} : { verticalAlign }),
    ...(textWrap === undefined ? {} : { textWrap }),
  };

  return { boxStyle, importedParagraphs };
}

/** Populates a `RichTextContainer` (`TextNode`, `ShapeNode`, `CellNode`, `NotesNode`) from imported paragraphs. */
export function populateRichTextNode(
  target: {
    content(...items: (string | CommonNode)[]): unknown;
  },
  importedParagraphs: readonly ImportedParagraph[],
): void {
  const paragraphNodes = importedParagraphs.map((para) => {
    const pNode = createParagraphNode(
      Object.keys(para.style).length === 0 ? {} : { style: para.style },
    );
    if (
      para.runs.length === 1 &&
      para.runs[0]!.kind === "text" &&
      Object.keys(para.runs[0]!.style).length === 0
    ) {
      pNode.content(para.runs[0]!.text);
    } else if (para.runs.length > 0) {
      pNode.content(
        ...para.runs.map((run) => {
          const runProps =
            Object.keys(run.style).length === 0 ? {} : { style: run.style };
          if (run.kind === "slide-number") {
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
  target.content(...paragraphNodes);
}

const OuterShadowXmlSchema = z.object({
  blurRad: ooxmlWritableExtentEmuSchema.optional(),
  dist: ooxmlWritableExtentEmuSchema.optional(),
  dir: ooxmlIntSchema.optional(),
  algn: z.string().optional(),
  rotWithShape: ooxmlBoolSchema.optional(),
});

function readOuterShadow(
  rPrCursor: XmlElementCursor,
  part: string,
  slideIndex: number | undefined,
  diagnostics: ImportDiagnostic[],
  allowShadowNone = false,
): Shadow | "none" | undefined {
  const effectLst = rPrCursor.child(A_NS, "effectLst");
  if (effectLst === undefined) return undefined;
  const outerShdw = effectLst.child(A_NS, "outerShdw");
  if (outerShdw === undefined) {
    return allowShadowNone && effectLst.element.children.length === 0
      ? "none"
      : undefined;
  }

  const raw = outerShdw.attrsObject([
    "blurRad",
    "dist",
    "dir",
    "algn",
    "rotWithShape",
  ]);
  const parsed = OuterShadowXmlSchema.safeParse(raw);
  if (!parsed.success) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part, xpath: outerShdw.xpath, slideIndex },
      attributeOrElement: "a:outerShdw",
      rawValue: JSON.stringify(raw),
    });
    outerShdw.suppressUnconsumed();
    return undefined;
  }

  const color = readColorElement(outerShdw, part, slideIndex, diagnostics);
  const blur =
    parsed.data.blurRad === undefined
      ? undefined
      : emuToPx(parsed.data.blurRad);
  const distance =
    parsed.data.dist === undefined ? undefined : emuToPx(parsed.data.dist);
  const angle =
    parsed.data.dir === undefined ? undefined : parsed.data.dir / 60_000;

  return {
    ...(color === undefined ? {} : { color }),
    ...(blur === undefined ? {} : { blur }),
    ...(distance === undefined ? {} : { distance }),
    ...(angle === undefined ? {} : { angle }),
  };
}
