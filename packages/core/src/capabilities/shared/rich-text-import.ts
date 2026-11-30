import { z } from "zod";

import {
  dateTimeFormatSchema,
  type DateTimeFormat,
} from "#/capabilities/shared/date-time.ts";
import { type ParagraphStyle } from "#/capabilities/shared/text-schemas.ts";
import { textStyleKeys, type TextStyle } from "#/kernel/capability.ts";
import type { CommonNode } from "#/kernel/document.ts";
import {
  cascadeDrawingParagraphProperties,
  readDrawingListStyles,
  readDrawingParagraphProperties,
  type DrawingParagraphProperties,
} from "#/kernel/pptx-read/drawing-list-import.ts";
import {
  A_NS,
  cascadeOoxmlTextDecoration,
  projectOoxmlTextDecoration,
  reportOoxmlTextDecorationLoss,
  type OoxmlTextDecoration,
  ooxmlBoolSchema,
  readEffectList,
  readOoxmlBoxInsets,
  readOoxmlRunAttrStyles,
  readOoxmlTextDecoration,
  readRunFillAndStroke,
  readRunFontSlots,
  XML_NS,
  type ImportDiagnostic,
  type ImportLocation,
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

const shapeFieldXmlSchema = TextFieldXmlSchema.omit({ id: true });

const anchorToVerticalAlign: Readonly<
  Record<"t" | "ctr" | "b", NonNullable<TextStyle["verticalAlign"]>>
> = {
  t: "top",
  ctr: "middle",
  b: "bottom",
};

type ParsedRunStyle = NonNullable<SpanDeclarationProps["style"]>;

type TextEffects = Pick<ParsedRunStyle, "color" | "textStroke">;

/** A bound slide keeps its native placeholder defaults. Consume the body-local overrides we can represent. */
function readPlaceholderListOverrides(
  body: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): readonly DrawingParagraphProperties[] | undefined {
  if (body.ignoreEmptyChild(A_NS, "lstStyle")) return undefined;
  const list = body.child(A_NS, "lstStyle");
  if (list === undefined) return undefined;
  const read = (name: string): DrawingParagraphProperties | undefined => {
    const properties = list.child(A_NS, name)?.child(A_NS, "defRPr");
    if (properties === undefined) return undefined;
    const decoration = readOoxmlTextDecoration(
      properties,
      location,
      diagnostics,
      true,
    );
    return {
      style: readRunFillAndStroke(properties, location, diagnostics),
      ...(decoration === undefined ? {} : { decoration }),
    };
  };
  const defaults = read("defPPr");
  return Array.from({ length: 9 }, (_, level) =>
    cascadeDrawingParagraphProperties(
      defaults,
      read(`lvl${level + 1}pPr`),
      level,
    ),
  );
}

/** Folds inherited text effects into paragraph style while leaving each run's override intact. */
function resolveParagraphTextEffects(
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
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
  allowShadowNone = false,
): {
  readonly style: ParsedRunStyle;
  readonly decoration?: OoxmlTextDecoration;
  readonly sizePt?: number;
  readonly inlineKind?: "sup" | "sub";
} {
  const attrStyles = readOoxmlRunAttrStyles({
    rPrCursor,
    location,
    diagnostics,
    allowBaseline: true,
    diagnoseUnsupportedEnums: true,
  });

  const { color, textStroke } = readRunFillAndStroke(
    rPrCursor,
    location,
    diagnostics,
  );
  const effects = rPrCursor.child(A_NS, "effectLst");
  const textShadow =
    effects === undefined
      ? undefined
      : (readEffectList(effects, location, diagnostics, "text").boxShadow ??
        (allowShadowNone && effects.element.children.length === 0
          ? "none"
          : undefined));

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
      ...(textShadow === undefined ? {} : { textShadow }),
      ...(textStroke === undefined ? {} : { textStroke }),
      ...(attrStyles.lang === undefined ? {} : { lang: attrStyles.lang }),
      ...(attrStyles.baselineShift === undefined
        ? {}
        : { baselineShift: attrStyles.baselineShift }),
    },
    ...(attrStyles.decoration === undefined
      ? {}
      : { decoration: attrStyles.decoration }),
    ...(attrStyles.sizePt === undefined ? {} : { sizePt: attrStyles.sizePt }),
    ...(attrStyles.inlineKind === undefined
      ? {}
      : { inlineKind: attrStyles.inlineKind }),
  };
}

type BodyLocation = ImportLocation & { readonly slideIndex: number };
type BodyHost = "free" | "shape" | "placeholder" | "unbound-placeholder";

function readInlineField(
  cursor: XmlElementCursor,
  location: BodyLocation,
  shape: boolean,
): ReturnType<TextInlineImportHandler["read"]> {
  const diagnostics: ImportDiagnostic[] = [];
  const rawField = cursor.attrsObject(["id", "type"]);
  const parsedField = (
    shape ? shapeFieldXmlSchema : TextFieldXmlSchema
  ).safeParse(rawField);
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
      location: { ...location, xpath: cursor.xpath },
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
      location: { ...location, xpath: cursor.xpath },
      namespaceUri: cursor.namespaceUri,
      localName: cursor.localName,
      mechanismHint: `${shape ? "field" : "text-field"}:${parsedField.data.type}`,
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
  read({ cursor, part, slideIndex }) {
    return readInlineField(cursor, { part, slideIndex }, false);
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
  /** A list style or paragraph run default gives an empty shape an editable text body. */
  readonly hasTextDefaults?: boolean;
};

function readParagraph(
  pCursor: XmlElementCursor,
  location: BodyLocation,
  diagnostics: ImportDiagnostic[],
  listStyles: readonly DrawingParagraphProperties[] | undefined,
  ancestorDecorations: readonly (OoxmlTextDecoration | undefined)[] | undefined,
  host: BodyHost,
): ImportedParagraph {
  const pPr = pCursor.child(A_NS, "pPr");
  const allowInheritedShadowClear =
    host === "placeholder" ||
    host === "unbound-placeholder" ||
    listStyles !== undefined;

  let hasDefaultRun = false;
  const readDefaultRun = (cursor: XmlElementCursor) => {
    hasDefaultRun = true;
    const {
      style: { baselineShift: _baselineShift, ...style },
      decoration,
    } = readRunProperties(
      cursor,
      location,
      diagnostics,
      allowInheritedShadowClear,
    );
    return { style, ...(decoration === undefined ? {} : { decoration }) };
  };
  const local =
    pPr === undefined
      ? undefined
      : readDrawingParagraphProperties(
          pPr,
          location,
          diagnostics,
          readDefaultRun,
        );
  const readShadowClear =
    allowInheritedShadowClear || local?.style.textShadow !== undefined;
  const lvl = local?.level;
  const inherited = listStyles?.[lvl ?? 0];
  const effective = cascadeDrawingParagraphProperties(
    host === "placeholder" ? undefined : inherited,
    local,
    lvl ?? 0,
  );
  const materializeListStyle =
    inherited !== undefined &&
    (Object.keys(inherited.style).length > 0 ||
      inherited.decoration !== undefined ||
      inherited.buNone ||
      inherited.spacingAfterPercent !== undefined);

  const localDecoration = cascadeOoxmlTextDecoration(
    inherited?.decoration,
    local?.decoration,
  );
  const decoration = cascadeOoxmlTextDecoration(
    ancestorDecorations?.[lvl ?? 0],
    localDecoration,
  );
  const hasLocalDecoration =
    inherited?.decoration !== undefined || local?.decoration !== undefined;
  // A paragraph without a modeled list resolves against level one in the author document.
  const needsLevelOverride =
    lvl !== undefined &&
    lvl > 0 &&
    effective.style.list === undefined &&
    projectOoxmlTextDecoration(ancestorDecorations?.[lvl]) !==
      projectOoxmlTextDecoration(ancestorDecorations?.[0]);
  const paragraphDecoration =
    hasLocalDecoration || needsLevelOverride
      ? (projectOoxmlTextDecoration(decoration) ?? "none")
      : undefined;
  const readInline = (
    properties: XmlElementCursor | undefined,
    position: XmlElementCursor,
  ) => {
    const parsed =
      properties === undefined
        ? { style: {} }
        : readRunProperties(properties, location, diagnostics, readShadowClear);
    const state = cascadeOoxmlTextDecoration(decoration, parsed.decoration);
    reportOoxmlTextDecorationLoss(
      state,
      { ...location, xpath: position.xpath },
      diagnostics,
    );
    const textDecoration = projectOoxmlTextDecoration(state);
    return {
      ...parsed,
      style: {
        ...parsed.style,
        ...(parsed.decoration === undefined || textDecoration === undefined
          ? {}
          : { textDecoration }),
      },
    };
  };

  const runs: ImportedRun[] = [];
  let endPara: ReturnType<typeof readRunProperties> | undefined;

  for (const child of pCursor.remainingElementChildren()) {
    if (child.namespaceUri === A_NS && child.localName === "r") {
      const rPr = child.child(A_NS, "rPr");
      const parsedRPr = readInline(rPr, child);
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
      const parsedRPr = readInline(rPr, child);
      runs.push({
        kind: parsedRPr.inlineKind ?? "text",
        text: "\n",
        style: parsedRPr.style,
        ...(parsedRPr.sizePt === undefined ? {} : { sizePt: parsedRPr.sizePt }),
      });
      continue;
    }
    if (child.namespaceUri === A_NS && child.localName === "fld") {
      const outcome = readInlineField(child, location, host === "shape");
      diagnostics.push(...outcome.diagnostics);
      if (outcome.kind === "unsupported" && host !== "shape") continue;
      const parsedRPr = readInline(outcome.rPrCursor, child);
      if (outcome.kind === "unsupported") {
        if (outcome.fallbackText !== "")
          runs.push({
            kind: parsedRPr.inlineKind ?? "text",
            text: outcome.fallbackText,
            style: parsedRPr.style,
            ...(parsedRPr.sizePt === undefined
              ? {}
              : { sizePt: parsedRPr.sizePt }),
          });
      } else {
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
        location,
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
      location: { ...location, xpath: child.xpath },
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
  const { align, lineHeight, spacingAfter, list } = effectiveStyle;
  const finalDecoration =
    runs.length === 0
      ? cascadeOoxmlTextDecoration(decoration, endPara?.decoration)
      : decoration;
  if (runs.length === 0)
    reportOoxmlTextDecorationLoss(
      finalDecoration,
      { ...location, xpath: pCursor.xpath },
      diagnostics,
    );
  const textDecoration =
    runs.length === 0 && endPara?.decoration !== undefined
      ? projectOoxmlTextDecoration(finalDecoration)
      : paragraphDecoration;

  const { baselineShift: _endBaselineShift, ...endStyle } =
    endPara?.style ?? {};
  const style: ParagraphStyle =
    host === "placeholder"
      ? {
          ...resolveParagraphTextEffects(inherited?.style, local?.style, runs),
          ...(align === undefined ? {} : { align }),
          ...(lineHeight === undefined ? {} : { lineHeight }),
          ...(spacingAfter === undefined ? {} : { spacingAfter }),
          ...(list === undefined ? {} : { list }),
        }
      : { ...effectiveStyle, ...(runs.length === 0 ? endStyle : {}) };

  return {
    runs,
    style: {
      ...style,
      ...(textDecoration === undefined ? {} : { textDecoration }),
    },
    ...(lvl === undefined ? {} : { level0: lvl }),
    ...(materializeListStyle || hasDefaultRun ? { hasTextDefaults: true } : {}),
    ...(effective.buNone ? { buNone: true } : {}),
  };
}

/** Converts DrawingML percentage space-after using the effective text size. */
function materializeDrawingParagraphStyle(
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
function readRichTextListStyles(
  txBody: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): readonly DrawingParagraphProperties[] | undefined {
  return readDrawingListStyles(
    txBody.child(A_NS, "lstStyle"),
    location,
    diagnostics,
    (cursor) => {
      const {
        style: { baselineShift: _baselineShift, ...style },
        decoration,
      } = readRunProperties(cursor, location, diagnostics, true);
      return { style, ...(decoration === undefined ? {} : { decoration }) };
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
  location: BodyLocation,
  diagnostics: ImportDiagnostic[],
  host: BodyHost = "free",
  ancestorDecorations?: readonly (OoxmlTextDecoration | undefined)[],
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
    const normAutofit = bodyPr.child(A_NS, "normAutofit");
    normAutofit?.attrsObject(["fontScale", "lnSpcReduction"]);
  }

  const listStyles =
    host === "placeholder"
      ? readPlaceholderListOverrides(txBody, location, diagnostics)
      : readRichTextListStyles(txBody, location, diagnostics);

  const importedParagraphs = txBody
    .children(A_NS, "p")
    .map((pCursor) =>
      readParagraph(
        pCursor,
        location,
        diagnostics,
        listStyles,
        ancestorDecorations,
        host,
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

/** Returns a flat TextStyle only when one whole paragraph can be expressed on the host. */
export function promoteSingleParagraph(
  paragraphs: readonly ImportedParagraph[],
):
  | {
      readonly style: TextStyle;
      readonly text?: string;
    }
  | undefined {
  if (paragraphs.length !== 1) return undefined;
  const paragraph = paragraphs[0]!;
  const { list, marginLeft, indent } = paragraph.style;
  if (list !== undefined || marginLeft !== undefined || indent !== undefined)
    return undefined;
  const run = paragraph.runs[0];
  if (
    paragraph.runs.length > 1 ||
    (run !== undefined &&
      (run.kind !== "text" || run.style.baselineShift !== undefined))
  )
    return undefined;
  const style = Object.fromEntries(
    Object.entries({ ...paragraph.style, ...run?.style }).filter(([key]) =>
      textStyleKeys.has(key),
    ),
  );
  return { style, ...(run === undefined ? {} : { text: run.text }) };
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
