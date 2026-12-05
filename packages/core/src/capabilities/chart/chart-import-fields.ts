import { z } from "zod";

import {
  schemeColorNameSchema,
  type ColorValue,
  type HexColor,
  type SchemeColorName,
} from "#/kernel/capability.ts";
import { readDrawingParagraphLayout } from "#/kernel/pptx-read/drawing-list-import.ts";
import {
  A_NS,
  C_NS,
  hexRgb6Schema,
  ooxmlBoolSchema,
  ooxmlIntSchema,
  ooxmlListLevelSchema,
  ooxmlNonNegativeIntSchema,
  ooxmlPositiveFixedAngleSchema,
  ooxmlPositiveLineWidthEmuSchema,
  ooxmlWritableExtentEmuSchema,
  cascadeOoxmlTextDecoration,
  type OoxmlTextDecoration,
  projectOoxmlTextDecoration,
  reportOoxmlTextDecorationLoss,
  readDrawingColor,
  readOoxmlRunAttrStyles,
  readOoxmlTextDecoration,
  readRunFillAndStroke,
  readRunFontSlots,
  type XmlElementCursor,
  emuToPx,
  type ImportDiagnostic,
  type ImportLocation,
} from "#/kernel/pptx-read/index.ts";
import { isCircularKind } from "#chart/circular-kind.ts";

import { readChartFill, type ChartFill } from "./chart-fill.ts";
import {
  chartDataLabelFieldOrder,
  chartDataLabelPositionFromNative,
  defaultChartDataLabelSeparator,
  type ChartDataLabelField,
  chartErrorBarValueTypeFromNative,
  chartLineDashFromNative,
  chartTrendlineTypeFromNative,
  hasAutomaticDataLabels,
  hasVisibleDataLabels,
  mergeDataLabels,
} from "./chart-labels.ts";
import { formatChartNumber } from "./chart-number-format.ts";
import {
  allowedDataLabelPositionsForKind,
  type ChartCustomErrorBars,
  type ChartDataLabelPosition,
  type ChartDataLabelSettings,
  type ChartDataLabels,
  type ChartErrorBarInclude,
  type ChartErrorBars,
  type ChartKind,
  type ChartLine,
  type ChartLineDash,
  type ChartMarker,
  type ChartStacking,
  type ChartTextStyle,
  type ChartTrendline,
} from "./chart-schema-fields.ts";

export const C14_NS =
  "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
const C15_NS = "http://schemas.microsoft.com/office/drawing/2012/chart";
export const WPS_ET_NS = "https://web.wps.cn/et/2018/main";

const C15_CAT_RANGE_EXT_URI = "{02D57815-91ED-43cb-92C2-25804820EDAC}";
const C15_DLBL_RANGE_FLAG_EXT_URI = "{CE6537A1-D6FC-4f65-9D91-7224C49458BB}";
const C16_UNIQUE_ID_EXT_URI = "{C3380CC4-5D6E-409C-BE32-E72D297353CC}";
export const WPS_CHART_PROPS_EXT_URI = "{0b15fc19-7d7d-44ad-8c2d-2c3a37ce22c3}";

const OoxmlFloatSchema = z
  .string()
  .transform((value) => Number(value.trim()))
  .refine((value) => Number.isFinite(value));

const SchemeColorSchema = z.object({
  val: schemeColorNameSchema,
});

const DLblPosSchema = z.object({
  val: z.enum([
    "ctr",
    "inEnd",
    "inBase",
    "outEnd",
    "bestFit",
    "l",
    "r",
    "b",
    "t",
  ]),
});
const MarkerSymbolSchema = z.object({
  val: z.enum([
    "auto",
    "circle",
    "dash",
    "diamond",
    "dot",
    "none",
    "plus",
    "square",
    "star",
    "triangle",
    "x",
  ]),
});
const ErrBarTypeSchema = z.object({
  val: z.enum(["both", "plus", "minus"]),
});

type XmlElement = XmlElementCursor["element"];

export function directElementChild(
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

function consumeAllAttributes(cursor: XmlElementCursor): void {
  const attrs = cursor.element.attributes;
  for (let i = 0; i < attrs.length; i += 1) {
    const attr = attrs.item(i);
    if (attr === null) continue;
    const ns = attr.namespaceURI ?? "";
    const local = attr.localName ?? attr.name;
    if (
      ns === "http://www.w3.org/2000/xmlns/" ||
      attr.name === "xmlns" ||
      attr.prefix === "xmlns"
    ) {
      continue;
    }
    cursor.consumeAttr(local, ns);
  }
}

/** Recursively consumes a known benign Office/WPS boilerplate element and its descendants. */
export function consumeSubtree(cursor: XmlElementCursor): void {
  consumeAllAttributes(cursor);
  for (const child of cursor.remainingElementChildren()) {
    consumeSubtree(child);
  }
}

/** A true native highlight has no flat editable equivalent. An explicit false is lossless. */
export function readBubbleHighlight(
  host: XmlElementCursor,
  ctx: ChartImportContext,
) {
  const node = host.child(C_NS, "bubble3D");
  if (node !== undefined && readBoolVal(node, true))
    ctx.diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      namespaceUri: node.namespaceUri,
      localName: node.localName,
      location: { ...ctx.location, xpath: node.xpath },
    });
}

export function readValAttr(
  cursor: XmlElementCursor | undefined,
): string | undefined {
  return cursor?.attr("val");
}

export function readBoolVal(
  cursor: XmlElementCursor | undefined,
  defaultValue?: boolean,
): boolean | undefined {
  if (cursor === undefined) return undefined;
  const raw = readValAttr(cursor);
  if (raw === undefined) return defaultValue;
  const parsed = ooxmlBoolSchema.safeParse(raw);
  return parsed.success ? parsed.data : undefined;
}

export function readIntVal(
  cursor: XmlElementCursor | undefined,
): number | undefined {
  const raw = readValAttr(cursor);
  if (raw === undefined) return undefined;
  const parsed = ooxmlIntSchema.safeParse(raw);
  return parsed.success ? parsed.data : undefined;
}

export function readFloatVal(
  cursor: XmlElementCursor | undefined,
): number | undefined {
  const raw = readValAttr(cursor);
  if (raw === undefined) return undefined;
  const parsed = OoxmlFloatSchema.safeParse(raw);
  return parsed.success ? parsed.data : undefined;
}

function readColorModifier(
  colorCursor: XmlElementCursor,
  localName: "alpha" | "lumMod" | "lumOff",
): number | undefined {
  const mod = colorCursor.child(A_NS, localName);
  if (mod === undefined) return undefined;
  const val = readIntVal(mod);
  if (val === undefined || val < 0 || val > 100_000) return undefined;
  return val / 100_000;
}

function readSolidFillColor(
  fillCursor: XmlElementCursor,
): ColorValue | undefined {
  const srgb = fillCursor.child(A_NS, "srgbClr");
  const scheme =
    srgb === undefined ? fillCursor.child(A_NS, "schemeClr") : undefined;
  const colorCursor = srgb ?? scheme;
  if (colorCursor === undefined) {
    consumeSubtree(fillCursor);
    return undefined;
  }

  let baseString: HexColor | undefined;
  let schemeSlot: SchemeColorName | undefined;
  if (srgb !== undefined) {
    const raw = srgb.attrsObject(["val"]);
    const parsed = hexRgb6Schema.safeParse(raw["val"]);
    if (parsed.success) {
      baseString = `#${parsed.data.toUpperCase()}`;
    }
  } else if (scheme !== undefined) {
    const raw = scheme.attrsObject(["val"]);
    const parsed = SchemeColorSchema.safeParse(raw);
    if (parsed.success) {
      schemeSlot = parsed.data.val;
    }
  }
  const lumMod = readColorModifier(colorCursor, "lumMod");
  const lumOff = readColorModifier(colorCursor, "lumOff");
  const alpha = readColorModifier(colorCursor, "alpha");
  consumeSubtree(colorCursor);

  const baseColor: ColorValue | undefined =
    schemeSlot !== undefined && (lumMod !== undefined || lumOff !== undefined)
      ? {
          slot: schemeSlot,
          lumMod: Math.min(1, lumMod ?? 1),
          ...(lumOff === undefined ? {} : { lumOff: Math.min(1, lumOff) }),
        }
      : (schemeSlot ?? baseString);

  if (baseColor === undefined) return undefined;
  return alpha === undefined ? baseColor : { color: baseColor, alpha };
}

function isEmptyXmlElement(el: XmlElementCursor["element"]): boolean {
  return el.children.length === 0 && el.attributes.length === 0;
}

function consumeBenignLineElement(spPr: XmlElementCursor): boolean {
  const lnEl = directElementChild(spPr.element, A_NS, "ln");
  if (lnEl === undefined) return false;
  const lnChildren = Array.from(lnEl.children);
  const hasNoFillChild = lnChildren.some(
    (c) => c.namespaceURI === A_NS && c.localName === "noFill",
  );
  if (!hasNoFillChild && lnChildren.length > 0) {
    return false;
  }
  const hasOnlyBenignChildren = lnChildren.every(
    (c) =>
      c.namespaceURI === A_NS &&
      (c.localName === "noFill" || c.localName === "round") &&
      isEmptyXmlElement(c),
  );
  if (!hasOnlyBenignChildren) return false;
  const ln = spPr.child(A_NS, "ln")!;
  ln.consumeAttr("w");
  ln.consumeAttr("cap");
  for (const child of ln.remainingElementChildren()) {
    consumeSubtree(child);
  }
  return true;
}

/** Reads the host's shape properties and reports unsupported fills on the shape itself. */
export function readChartSpPr(
  host: XmlElementCursor,
  ctx: ChartImportContext,
  supportsGradient = false,
): XmlElementCursor | undefined {
  const spPr = host.child(C_NS, "spPr");
  const fills =
    spPr?.matchingChildren(
      (element) =>
        element.namespaceURI === A_NS &&
        (element.localName === "blipFill" ||
          (!supportsGradient && element.localName === "gradFill") ||
          element.localName === "pattFill"),
    ) ?? [];
  for (const fill of fills) {
    ctx.diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: { ...ctx.location, xpath: fill.xpath },
      namespaceUri: fill.namespaceUri,
      localName: fill.localName,
      mechanismHint: "chart-shape-fill",
    });
    fill.suppressUnconsumed();
  }
  return spPr;
}

export function consumeBenignChartSpPr(spPr: XmlElementCursor): void {
  const noFillEl = directElementChild(spPr.element, A_NS, "noFill");
  if (noFillEl !== undefined && isEmptyXmlElement(noFillEl)) {
    spPr.child(A_NS, "noFill");
  }
  consumeBenignLineElement(spPr);
  const effectEl = directElementChild(spPr.element, A_NS, "effectLst");
  if (effectEl !== undefined && isEmptyXmlElement(effectEl)) {
    spPr.child(A_NS, "effectLst");
  }
  const extEl = directElementChild(spPr.element, A_NS, "extLst");
  if (extEl !== undefined && isEmptyXmlElement(extEl)) {
    spPr.child(A_NS, "extLst");
  }
}

export function readFrameShape(
  host: XmlElementCursor,
  ctx: ChartImportContext,
) {
  const spPr = readChartSpPr(host, ctx, true);
  if (spPr === undefined) return {};
  const fill = readChartFill(spPr, ctx);
  const { line, noLine } = readLineFromSpPr(spPr);
  consumeBenignChartSpPr(spPr);
  return {
    ...(fill === undefined ? {} : { fill }),
    ...(noLine
      ? { border: "none" as const }
      : line === undefined
        ? {}
        : { border: line }),
  };
}

export function readLineFromSpPr(spPr: XmlElementCursor): {
  readonly noLine: boolean;
  readonly line?: ChartLine;
} {
  const ln = spPr.child(A_NS, "ln");
  if (ln === undefined) return { noLine: false };
  const noFill = ln.child(A_NS, "noFill");
  const rawW = ln.attr("w");
  ln.consumeAttr("cap");
  const solidFill = ln.child(A_NS, "solidFill");
  const color =
    solidFill === undefined ? undefined : readSolidFillColor(solidFill);
  const prstDash = ln.child(A_NS, "prstDash");
  let dash: ChartLineDash | undefined;
  if (prstDash !== undefined) {
    const rawDash = prstDash.attrsObject(["val"])["val"];
    if (rawDash !== undefined) {
      dash = chartLineDashFromNative[rawDash];
    }
  }
  const roundEl = directElementChild(ln.element, A_NS, "round");
  if (roundEl !== undefined && isEmptyXmlElement(roundEl)) {
    ln.child(A_NS, "round");
  }
  // Width and dash can remain on a line whose paint has been explicitly cleared.
  if (noFill !== undefined) return { noLine: true };
  let width: number | undefined;
  if (rawW !== undefined) {
    const parsedW = ooxmlPositiveLineWidthEmuSchema.safeParse(rawW);
    if (parsedW.success) {
      width = emuToPx(parsedW.data);
    }
  }
  if (color === undefined && width === undefined && dash === undefined) {
    return { noLine: false };
  }
  return {
    noLine: false,
    line: {
      ...(color === undefined ? {} : { color }),
      ...(width === undefined ? {} : { width }),
      ...(dash === undefined ? {} : { dash }),
    },
  };
}

export function readSeriesSpPr(spPr: XmlElementCursor): {
  readonly color?: ColorValue;
  readonly line?: ChartLine;
} {
  const solidFill = spPr.child(A_NS, "solidFill");
  const color =
    solidFill === undefined ? undefined : readSolidFillColor(solidFill);
  const { line } = readLineFromSpPr(spPr);
  consumeBenignChartSpPr(spPr);
  return {
    ...(color === undefined ? {} : { color }),
    ...(line === undefined ? {} : { line }),
  };
}

const chartShadowGeometrySchema = z.object({
  blurRad: ooxmlWritableExtentEmuSchema.optional(),
  dist: ooxmlWritableExtentEmuSchema.optional(),
  dir: ooxmlPositiveFixedAngleSchema.optional(),
});

function readChartOuterShadow(
  rPrCursor: XmlElementCursor,
  ctx: ChartImportContext,
): ChartTextStyle["textShadow"] {
  // Only an empty list clears an inherited shadow.
  if (rPrCursor.ignoreEmptyChild(A_NS, "effectLst")) return "none";
  const effectLst = rPrCursor.child(A_NS, "effectLst");
  if (effectLst === undefined) return undefined;
  const outerShdw = effectLst.child(A_NS, "outerShdw");
  for (const effect of effectLst.remainingElementChildren()) {
    ctx.diagnostics.push({
      code: "unconsumed-xml",
      category: "unsupported",
      disposition: "omitted",
      location: { ...ctx.location, xpath: effect.xpath },
      kind: "element",
      namespaceUri: effect.namespaceUri,
      localName: effect.localName,
    });
    effect.suppressUnconsumed();
  }
  if (outerShdw === undefined) return undefined;
  const attributes = outerShdw.attrsObject(["blurRad", "dist", "dir"]);
  outerShdw.consumeAttr("algn");
  outerShdw.consumeAttr("rotWithShape");
  const color = readDrawingColor(outerShdw, ctx.location, ctx.diagnostics);
  consumeSubtree(outerShdw);
  const geometry = chartShadowGeometrySchema.safeParse(attributes);
  if (!geometry.success) {
    const invalidAttributes = new Set(
      geometry.error.issues.map((issue) => String(issue.path[0])),
    );
    for (const name of invalidAttributes) {
      ctx.diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...ctx.location, xpath: `${outerShdw.xpath}/@${name}` },
        attributeOrElement: `a:outerShdw/@${name}`,
        rawValue: attributes[name] ?? "",
      });
    }
    return undefined;
  }
  const { blurRad, dist, dir } = geometry.data;
  return {
    ...(color === undefined ? {} : { color }),
    ...(blurRad === undefined ? {} : { blur: emuToPx(blurRad) }),
    ...(dist === undefined ? {} : { distance: emuToPx(dist) }),
    ...(dir === undefined ? {} : { angle: dir / 60_000 }),
  };
}

export type ChartImportContext = {
  readonly readBubbleSize?: (
    series: XmlElement,
    sizes: readonly (number | null)[],
  ) => readonly (number | null)[];
  readonly readWorkbookNumericRange?: (
    formula: string,
  ) => readonly string[] | undefined;
  readonly dateOffset: number;
  readonly reportedLabelFallbacks: Set<string>;
  readonly location: ImportLocation;
  readonly diagnostics: ImportDiagnostic[];
};

export type NativeChartTextStyle = Omit<ChartTextStyle, "textDecoration"> & {
  readonly decoration?: OoxmlTextDecoration;
};

/** Keep both native axes until the final chart text position is known. */
export function cascadeChartStyle(
  inherited: NativeChartTextStyle | undefined,
  local: NativeChartTextStyle | undefined,
): NativeChartTextStyle {
  return {
    ...inherited,
    ...local,
    ...(local?.decoration === undefined
      ? {}
      : {
          decoration: cascadeOoxmlTextDecoration(
            inherited?.decoration,
            local.decoration,
          ),
        }),
  };
}

export function projectChartStyle(
  native: NativeChartTextStyle,
): ChartTextStyle {
  const { decoration, ...style } = native;
  const textDecoration = projectOoxmlTextDecoration(decoration);
  return {
    ...style,
    ...(textDecoration === undefined ? {} : { textDecoration }),
  };
}

export function diffNativeChartStyle(
  local: NativeChartTextStyle | undefined,
  inherited: NativeChartTextStyle | undefined,
): ChartTextStyle | undefined {
  return local === undefined
    ? undefined
    : diffChartTextStyle(
        projectChartStyle(cascadeChartStyle(inherited, local)),
        projectChartStyle(inherited ?? {}),
      );
}

export function readChartRunProperties(
  rPrCursor: XmlElementCursor,
  ctx: ChartImportContext,
): NativeChartTextStyle {
  const attrStyles = readOoxmlRunAttrStyles({
    rPrCursor,
    location: ctx.location,
    diagnostics: ctx.diagnostics,
    allowBaseline: false,
    diagnoseUnsupportedEnums: true,
  });

  const { color, textStroke } = readRunFillAndStroke(
    rPrCursor,
    ctx.location,
    ctx.diagnostics,
  );
  const textShadow = readChartOuterShadow(rPrCursor, ctx);

  const { fontFamily, eastAsianFontFamily } = readRunFontSlots(rPrCursor);
  consumeSubtree(rPrCursor);

  return {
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
    ...(attrStyles.decoration === undefined
      ? {}
      : { decoration: attrStyles.decoration }),
    ...(textShadow === undefined ? {} : { textShadow }),
    ...(textStroke === undefined ? {} : { textStroke }),
    ...(attrStyles.lang === undefined ? {} : { lang: attrStyles.lang }),
  };
}

export function readChartTextBodyStyle(
  cursor: XmlElementCursor,
): ChartTextStyle {
  let verticalAlign: ChartTextStyle["verticalAlign"];
  let rotation: number | undefined;
  const bodyPr = cursor.child(A_NS, "bodyPr");
  if (bodyPr !== undefined) {
    const raw = bodyPr.attr("rot");
    const angle = raw === undefined ? NaN : Number(raw) / 60000;
    if (Number.isFinite(angle) && Math.abs(angle) <= 90) rotation = angle;
    const anchor = bodyPr.attr("anchor");
    if (anchor === "t") verticalAlign = "top";
    else if (anchor === "ctr") verticalAlign = "middle";
    else if (anchor === "b") verticalAlign = "bottom";
    consumeSubtree(bodyPr);
  }

  return {
    ...(verticalAlign === undefined ? {} : { verticalAlign }),
    ...(rotation === undefined ? {} : { rotation }),
  };
}

function readChartListDecorations(
  body: XmlElementCursor,
  ctx: ChartImportContext,
): readonly (OoxmlTextDecoration | undefined)[] | undefined {
  if (body.ignoreEmptyChild(A_NS, "lstStyle")) return undefined;
  const list = body.child(A_NS, "lstStyle");
  if (list === undefined) return undefined;
  const read = (name: string) => {
    const defaults = list.child(A_NS, name)?.child(A_NS, "defRPr");
    return defaults === undefined
      ? undefined
      : readOoxmlTextDecoration(defaults, ctx.location, ctx.diagnostics, true);
  };
  const base = read("defPPr");
  return Array.from({ length: 9 }, (_, index) => {
    const level = read(`lvl${index + 1}pPr`);
    return level === undefined ? base : cascadeOoxmlTextDecoration(base, level);
  });
}

export function readChartParagraphStyle(
  pPr: XmlElementCursor | undefined,
  ctx: ChartImportContext,
  levels?: readonly (OoxmlTextDecoration | undefined)[],
): NativeChartTextStyle {
  const level = ooxmlListLevelSchema.safeParse(pPr?.attr("lvl"));
  const decoration = levels?.[level.success ? level.data : 0];
  const inherited = decoration === undefined ? {} : { decoration };
  if (pPr === undefined) return inherited;
  const layout = readDrawingParagraphLayout(pPr, ctx.location, ctx.diagnostics);
  const defRPr = pPr.child(A_NS, "defRPr");
  const defStyle =
    defRPr === undefined ? {} : readChartRunProperties(defRPr, ctx);
  // Chart text consumes other spacing forms, including percentage spacing after a paragraph.
  for (const name of ["lnSpc", "spcAft"]) {
    const spacing = pPr.child(A_NS, name);
    if (spacing !== undefined) consumeSubtree(spacing);
  }
  consumeSubtree(pPr);
  return { ...cascadeChartStyle(inherited, defStyle), ...layout };
}

export function readChartTextProperties(
  txPrCursor: XmlElementCursor,
  ctx: ChartImportContext,
): NativeChartTextStyle | undefined {
  const body = readChartTextBodyStyle(txPrCursor);
  const p = txPrCursor.child(A_NS, "p");
  if (p === undefined) {
    consumeSubtree(txPrCursor);
    return Object.keys(body).length === 0 ? undefined : body;
  }
  const defaults = readChartParagraphStyle(
    p.child(A_NS, "pPr"),
    ctx,
    readChartListDecorations(txPrCursor, ctx),
  );
  const rPr = p.child(A_NS, "r")?.child(A_NS, "rPr");
  const runStyle = rPr === undefined ? {} : readChartRunProperties(rPr, ctx);
  let endLang: string | undefined;
  const endParaRPr = p.child(A_NS, "endParaRPr");
  if (endParaRPr !== undefined) {
    const endAttrs = readOoxmlRunAttrStyles({
      rPrCursor: endParaRPr,
      location: ctx.location,
      diagnostics: ctx.diagnostics,
      allowBaseline: false,
      diagnoseUnsupportedEnums: true,
    });
    if (endAttrs.lang !== undefined) endLang = endAttrs.lang;
    consumeSubtree(endParaRPr);
  }
  consumeSubtree(txPrCursor);

  const merged: NativeChartTextStyle = {
    ...body,
    ...cascadeChartStyle(defaults, runStyle),
    ...(endLang !== undefined &&
    defaults.lang === undefined &&
    runStyle.lang === undefined
      ? { lang: endLang }
      : {}),
  };
  return Object.keys(merged).length === 0 ? undefined : merged;
}

function fontSizePointsValue(
  value: ChartTextStyle["fontSize"],
): number | undefined {
  if (typeof value === "number") return value * 0.75;
  if (typeof value === "string") {
    if (value.endsWith("pt")) return Number(value.slice(0, -2));
    if (value.endsWith("px")) return Number(value.slice(0, -2)) * 0.75;
  }
  return undefined;
}

export function stableJsonEqual(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (
    typeof left !== "object" ||
    typeof right !== "object" ||
    left === null ||
    right === null
  ) {
    return false;
  }
  const leftKeys = Object.keys(left as Record<string, unknown>).filter(
    (k) => (left as Record<string, unknown>)[k] !== undefined,
  );
  const rightKeys = Object.keys(right as Record<string, unknown>).filter(
    (k) => (right as Record<string, unknown>)[k] !== undefined,
  );
  if (leftKeys.length !== rightKeys.length) return false;
  return leftKeys.every((key) =>
    stableJsonEqual(
      (left as Record<string, unknown>)[key],
      (right as Record<string, unknown>)[key],
    ),
  );
}

function styleFieldEqual(
  key: keyof ChartTextStyle,
  left: unknown,
  right: unknown,
): boolean {
  if (left === right) return true;
  if (key === "fontSize" || key === "lineHeight") {
    if (
      key === "lineHeight" &&
      typeof left === "string" &&
      typeof right === "string" &&
      left.endsWith("%") &&
      right.endsWith("%")
    ) {
      return (
        Math.abs(Number(left.slice(0, -1)) - Number(right.slice(0, -1))) < 1e-6
      );
    }
    const lPt = fontSizePointsValue(left as ChartTextStyle["fontSize"]);
    const rPt = fontSizePointsValue(right as ChartTextStyle["fontSize"]);
    return lPt !== undefined && rPt !== undefined && Math.abs(lPt - rPt) < 1e-6;
  }
  return stableJsonEqual(left, right);
}

function diffChartTextStyle(
  child: ChartTextStyle | undefined,
  inherited: ChartTextStyle | undefined,
): ChartTextStyle | undefined {
  if (child === undefined) return undefined;
  const baseline: ChartTextStyle = {
    fontWeight: "normal",
    fontStyle: "normal",
    verticalAlign: "top",
    textDecoration: "none",
    textTransform: "none",
    textShadow: "none",
    letterSpacing: 0,
    spacingAfter: 0,
    color: "dk1",
    ...inherited,
  };
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(child)) {
    if (value === undefined) continue;
    const baseValue = (baseline as Record<string, unknown>)[key];
    if (!styleFieldEqual(key as keyof ChartTextStyle, value, baseValue)) {
      out[key] = value;
    }
  }
  return Object.keys(out).length === 0 ? undefined : out;
}

type StringDataSourceResult = {
  readonly formula?: string;
  readonly values: readonly string[];
};

function readPtCount(container: XmlElementCursor): number | undefined {
  const ptCountCursor = container.child(C_NS, "ptCount");
  if (ptCountCursor === undefined) return undefined;
  const raw = readValAttr(ptCountCursor);
  if (raw === undefined) return undefined;
  const parsed = ooxmlNonNegativeIntSchema.safeParse(raw);
  return parsed.success ? parsed.data : undefined;
}

function readStringCacheOrLit(container: XmlElementCursor): readonly string[] {
  const ptCount = readPtCount(container) ?? 0;
  const pts = container.children(C_NS, "pt");
  const size = Math.max(ptCount, pts.length);
  if (size === 0) {
    consumeSubtree(container);
    return [];
  }
  const result = Array.from<string>({ length: size }).fill("");
  for (const pt of pts) {
    const rawIdx = pt.attr("idx");
    const parsedIdx =
      rawIdx === undefined
        ? undefined
        : ooxmlNonNegativeIntSchema.safeParse(rawIdx);
    const v = pt.child(C_NS, "v");
    const text = v?.textContent ?? "";
    consumeSubtree(pt);
    if (parsedIdx?.success && parsedIdx.data < result.length) {
      result[parsedIdx.data] = text;
    }
  }
  consumeSubtree(container);
  return result;
}

function readNumericCacheOrLitAsStrings(
  container: XmlElementCursor,
): readonly string[] {
  const formatCode = container.child(C_NS, "formatCode");
  if (formatCode !== undefined) consumeSubtree(formatCode);
  return readStringCacheOrLit(container);
}

function readNumericCacheOrLit(
  container: XmlElementCursor,
): readonly (number | null)[] {
  const formatCode = container.child(C_NS, "formatCode");
  if (formatCode !== undefined) consumeSubtree(formatCode);
  const ptCount = readPtCount(container);
  const pts = container.children(C_NS, "pt");
  if (ptCount === undefined && pts.length === 0) {
    consumeSubtree(container);
    return [];
  }
  const length = ptCount ?? pts.length;
  const result = Array.from<number | null>({ length }).fill(null);
  for (const pt of pts) {
    const rawIdx = pt.attr("idx");
    pt.consumeAttr("formatCode");
    const parsedIdx =
      rawIdx === undefined
        ? undefined
        : ooxmlNonNegativeIntSchema.safeParse(rawIdx);
    const v = pt.child(C_NS, "v");
    const rawVal = v?.textContent.trim();
    consumeSubtree(pt);
    if (
      parsedIdx?.success &&
      parsedIdx.data < result.length &&
      rawVal !== undefined &&
      rawVal !== ""
    ) {
      const numeric = Number(rawVal);
      if (Number.isFinite(numeric)) {
        result[parsedIdx.data] = numeric;
      }
    }
  }
  consumeSubtree(container);
  return result;
}

export function readStringDataSource(
  sourceCursor: XmlElementCursor,
  ctx: ChartImportContext,
): StringDataSourceResult {
  const strRef = sourceCursor.child(C_NS, "strRef");
  if (strRef !== undefined) {
    const f = strRef.child(C_NS, "f");
    const formula = f?.textContent;
    const strCache = strRef.child(C_NS, "strCache");
    const values = strCache === undefined ? [] : readStringCacheOrLit(strCache);
    consumeSubtree(strRef);
    return { ...(formula === undefined ? {} : { formula }), values };
  }
  const strLit = sourceCursor.child(C_NS, "strLit");
  if (strLit !== undefined) {
    return { values: readStringCacheOrLit(strLit) };
  }
  const numRef = sourceCursor.child(C_NS, "numRef");
  if (numRef !== undefined) {
    const f = numRef.child(C_NS, "f");
    const formula = f?.textContent;
    const numCache = numRef.child(C_NS, "numCache");
    const cachedValues =
      numCache === undefined ? [] : readNumericCacheOrLitAsStrings(numCache);
    consumeSubtree(numRef);
    const values =
      formula !== undefined &&
      cachedValues.every((value) => value.trim() === "")
        ? (ctx.readWorkbookNumericRange?.(formula) ?? cachedValues)
        : cachedValues;
    return { ...(formula === undefined ? {} : { formula }), values };
  }
  const numLit = sourceCursor.child(C_NS, "numLit");
  if (numLit !== undefined) {
    return { values: readNumericCacheOrLitAsStrings(numLit) };
  }
  const multiLvlStrRef = sourceCursor.child(C_NS, "multiLvlStrRef");
  if (multiLvlStrRef !== undefined) {
    const f = multiLvlStrRef.child(C_NS, "f");
    const formula = f?.textContent;
    const cache = multiLvlStrRef.child(C_NS, "multiLvlStrCache");
    let values: readonly string[] = [];
    if (cache !== undefined) {
      const ptCount = readPtCount(cache) ?? 0;
      const first = cache.child(C_NS, "lvl");
      if (ptCount > 0 && first !== undefined) {
        const arr = Array.from<string>({ length: ptCount }).fill("");
        for (const pt of first.children(C_NS, "pt")) {
          const rawIdx = pt.attr("idx");
          const parsedIdx =
            rawIdx === undefined
              ? undefined
              : ooxmlNonNegativeIntSchema.safeParse(rawIdx);
          const v = pt.child(C_NS, "v");
          if (
            parsedIdx?.success &&
            parsedIdx.data < arr.length &&
            v !== undefined
          ) {
            arr[parsedIdx.data] = v.textContent;
          }
          consumeSubtree(pt);
        }
        values = arr;
      }
      consumeSubtree(cache);
    }
    // A cache-less reference also occurs when a desktop editor saves an empty series.
    const location = { ...ctx.location, xpath: multiLvlStrRef.xpath };
    if (values.length === 0) {
      ctx.diagnostics.push({
        code: "unsupported-mechanism",
        category: "unsupported",
        disposition: "omitted",
        location,
        namespaceUri: multiLvlStrRef.namespaceUri,
        localName: multiLvlStrRef.localName,
      });
    } else
      ctx.diagnostics.push({
        code: "compatibility-fallback",
        category: "unsupported",
        disposition: "fallback",
        location,
        preferredMechanism: "multiLvlStrRef",
        selectedFallback: "single-level categories",
        loss: {
          lost: "native-mechanism",
          retainedAs: "single-level categories",
        },
      });
    multiLvlStrRef.suppressUnconsumed();
    return { ...(formula === undefined ? {} : { formula }), values };
  }
  return { values: [] };
}

export function readNumericDataSource(
  sourceCursor: XmlElementCursor,
): readonly (number | null)[] {
  const numRef = sourceCursor.child(C_NS, "numRef");
  if (numRef !== undefined) {
    const f = numRef.child(C_NS, "f");
    if (f !== undefined) consumeSubtree(f);
    const numCache = numRef.child(C_NS, "numCache");
    const values =
      numCache === undefined ? [] : readNumericCacheOrLit(numCache);
    consumeSubtree(numRef);
    return values;
  }
  const numLit = sourceCursor.child(C_NS, "numLit");
  if (numLit !== undefined) {
    return readNumericCacheOrLit(numLit);
  }
  return [];
}

export function readSeriesName(
  txCursor: XmlElementCursor | undefined,
): string | undefined {
  if (txCursor === undefined) return undefined;
  const strRef = txCursor.child(C_NS, "strRef");
  if (strRef !== undefined) {
    const f = strRef.child(C_NS, "f");
    if (f !== undefined) consumeSubtree(f);
    const strCache = strRef.child(C_NS, "strCache");
    const values = strCache === undefined ? [] : readStringCacheOrLit(strCache);
    consumeSubtree(strRef);
    consumeSubtree(txCursor);
    return values[0];
  }
  const v = txCursor.child(C_NS, "v");
  const text = v?.textContent;
  consumeSubtree(txCursor);
  return text;
}

export function readMarkerElement(
  markerCursor: XmlElementCursor,
  ctx: ChartImportContext,
): boolean | ChartMarker | undefined {
  const symbolCursor = markerCursor.child(C_NS, "symbol");
  const parsedSymbol =
    symbolCursor === undefined
      ? undefined
      : MarkerSymbolSchema.safeParse(symbolCursor.attrsObject(["val"]));
  const symbol = parsedSymbol?.success ? parsedSymbol.data.val : undefined;
  const size = readIntVal(markerCursor.child(C_NS, "size"));
  const spPr = readChartSpPr(markerCursor, ctx, true);
  let fill: ChartFill | undefined;
  let line: ChartLine | undefined;
  if (spPr !== undefined) {
    fill = readChartFill(spPr, ctx);
    const lineRes = readLineFromSpPr(spPr);
    line = lineRes.line;
    consumeSubtree(spPr);
  }
  consumeSubtree(markerCursor);
  if (
    symbol === "none" &&
    size === undefined &&
    fill === undefined &&
    line === undefined
  ) {
    return false;
  }
  if (
    symbol === undefined &&
    size === undefined &&
    fill === undefined &&
    line === undefined
  ) {
    return undefined;
  }
  return {
    ...(symbol === undefined ? {} : { symbol: symbol }),
    ...(size !== undefined && size >= 2 && size <= 72 ? { size } : {}),
    ...(fill === undefined ? {} : { fill }),
    ...(line === undefined ? {} : { line }),
  };
}

type NativeCategoryFlags = {
  readonly name?: boolean;
  readonly range?: boolean;
};

/** Resolve same-node category aliases before cascading the two independent switches. */
export function mergeCategoryFlags(
  categoryRange: boolean,
  ...levels: readonly (NativeCategoryFlags | undefined)[]
): NativeCategoryFlags {
  const flags: { name?: boolean; range?: boolean } = {};
  for (const level of levels) {
    if (level?.name !== undefined) {
      // A name emitted alongside its own category-range switch is its compatibility fallback.
      flags.name = level.name && !(categoryRange && level.range !== undefined);
    }
    if (level?.range !== undefined) flags.range = level.range;
  }
  return flags;
}

export function categoryLabelOverride(
  local: NativeCategoryFlags,
  parent?: NativeCategoryFlags,
  inheritedCategory?: boolean,
): boolean | undefined {
  const name = local.name ?? parent?.name;
  const range = local.range ?? parent?.range;
  const enabled = name === true || range === true;
  return local.name || local.range || enabled !== (inheritedCategory === true)
    ? enabled
    : undefined;
}

type ImportedPointLabel = {
  readonly categoryFlags?: NativeCategoryFlags;
  readonly settings: false | ChartDataLabelSettings;
  readonly source?: ImportedPointLabelText;
  readonly style?: NativeChartTextStyle;
  readonly xpath: string;
};

export type ImportedDataLabelsResult = {
  readonly categoryFlags?: NativeCategoryFlags;
  readonly dataLabels?: false | ChartDataLabelSettings;
  readonly pointLabels: ReadonlyMap<number, ImportedPointLabel>;
  readonly style?: NativeChartTextStyle;
};

type PointLabelData = {
  readonly seriesName: string;
  readonly category?: string | undefined;
  readonly xValue?: number | null | undefined;
  readonly value?: number | null | undefined;
  readonly percent?: number | undefined;
  readonly cellRange?: string | undefined;
};

type PointLabelField = ChartDataLabelField | "cellRange";
type PointLabelToken = {
  readonly text: string;
  readonly field?: PointLabelField | undefined;
  readonly style?: NativeChartTextStyle;
  readonly xpath?: string;
};

type PointLabelText = {
  readonly xpath: string;
  readonly bodyStyle?: ChartTextStyle;
  readonly tokens: readonly PointLabelToken[];
  readonly hasFields: boolean;
};

type ImportedPointLabelText =
  | PointLabelText
  | {
      readonly xpath: string;
      readonly hasFields: false;
      readonly resolved: ReturnType<typeof resolvePointLabelText>;
    };

function readPointLabelField(
  nativeType: string | undefined,
  scatter: boolean,
): PointLabelField | undefined {
  if (nativeType === undefined) return undefined;
  switch (nativeType.toUpperCase()) {
    case "SERIESNAME":
      return "seriesName";
    case "CATEGORYNAME":
      return scatter ? "xValue" : "category";
    case "XVALUE":
      return "xValue";
    case "VALUE":
    case "YVALUE":
      return "value";
    case "PERCENTAGE":
      return "percent";
    case "CELLRANGE":
      return "cellRange";
    default:
      return undefined;
  }
}

function formatPointLabelField(
  field: PointLabelField | undefined,
  point: PointLabelData,
  numberFormat: string | undefined,
): string | undefined {
  if (field === undefined) return undefined;
  const data = point[field];
  return typeof data === "number"
    ? formatChartNumber(
        data,
        numberFormat ?? (field === "percent" ? "0%" : undefined),
      )
    : (data ?? undefined);
}

function isAutomaticPointLabel(
  tokens: readonly PointLabelToken[],
  settings: ChartDataLabelSettings,
): boolean {
  const fields = chartDataLabelFieldOrder.filter(
    (field) => settings[field] === true,
  );
  const separator = settings.separator ?? defaultChartDataLabelSeparator;
  let index = 0;
  let literal = "";
  for (const token of tokens) {
    if (!("field" in token)) {
      literal += token.text;
    } else {
      if (
        literal !== (index === 0 ? "" : separator) ||
        token.field !== fields[index] ||
        index >= fields.length
      ) {
        return false;
      }
      literal = "";
      index += 1;
    }
  }
  return index === fields.length && literal === "";
}

/** Reads the XML once; group point labels may be evaluated for several series. */
function readPointLabelText(
  tx: XmlElementCursor,
  kind: ChartKind,
  ctx: ChartImportContext,
): PointLabelText {
  const rich = tx.child(C_NS, "rich");
  if (rich === undefined) {
    const strRef = tx.child(C_NS, "strRef");
    const cache = strRef?.child(C_NS, "strCache");
    const first = cache?.child(C_NS, "pt");
    const text = first?.child(C_NS, "v")?.textContent ?? "";
    if (first !== undefined) consumeSubtree(first);
    if (cache !== undefined) consumeSubtree(cache);
    if (strRef !== undefined) consumeSubtree(strRef);
    consumeSubtree(tx);
    return {
      xpath: tx.xpath,
      tokens: [{ text }],
      hasFields: false,
    };
  }

  const body = readChartTextBodyStyle(rich);
  const levels = readChartListDecorations(rich, ctx);
  const tokens: PointLabelToken[] = [];
  let hasFields = false;
  for (const [index, paragraph] of rich.children(A_NS, "p").entries()) {
    if (index > 0) tokens.push({ text: "\n" });
    const paragraphStyle = readChartParagraphStyle(
      paragraph.child(A_NS, "pPr"),
      ctx,
      levels,
    );
    const endParaRPr = paragraph.child(A_NS, "endParaRPr");
    if (endParaRPr !== undefined) consumeSubtree(endParaRPr);
    const inlines = paragraph.matchingChildren(
      (child) =>
        child.namespaceURI === A_NS &&
        (child.localName === "r" ||
          child.localName === "br" ||
          child.localName === "fld"),
    );
    for (const child of inlines) {
      if (child.localName === "br") {
        tokens.push({ text: "\n" });
      } else {
        const textNode = child.child(A_NS, "t");
        const text = textNode?.textContent ?? "";
        if (textNode !== undefined) consumeSubtree(textNode);
        const rPr = child.child(A_NS, "rPr");
        const run = rPr === undefined ? {} : readChartRunProperties(rPr, ctx);
        const style = { ...body, ...cascadeChartStyle(paragraphStyle, run) };
        if (child.localName === "fld") {
          hasFields = true;
          const field = readPointLabelField(
            child.attr("type"),
            kind === "scatter" || kind === "bubble",
          );
          tokens.push({ text, style, field, xpath: child.xpath });
        } else {
          tokens.push({ text, style, xpath: child.xpath });
        }
      }
      consumeSubtree(child);
    }
    consumeSubtree(paragraph);
  }
  consumeSubtree(rich);
  consumeSubtree(tx);
  return { xpath: rich.xpath, bodyStyle: body, tokens, hasFields };
}

/** Resolves cached or dynamic text and retains the first visible run's style. */
function resolvePointLabelText(
  source: PointLabelText,
  base: NativeChartTextStyle,
  settings: ChartDataLabelSettings,
  point?: PointLabelData,
) {
  let style: ChartTextStyle | undefined;
  const decorations: { xpath: string; state: OoxmlTextDecoration }[] = [];
  let mixedStyles = false;
  let text = "";
  for (const token of source.tokens) {
    const value =
      "field" in token && point !== undefined
        ? (formatPointLabelField(token.field, point, settings.numberFormat) ??
          token.text)
        : token.text;
    text += value;
    if (value === "" || token.style === undefined) continue;
    const native = cascadeChartStyle(base, token.style);
    const projected = projectChartStyle(native);
    if (native.decoration !== undefined && token.xpath !== undefined) {
      decorations.push({ xpath: token.xpath, state: native.decoration });
    }
    if (style === undefined) {
      style = projected;
    } else if (!mixedStyles) {
      mixedStyles =
        diffChartTextStyle(projected, style) !== undefined ||
        diffChartTextStyle(style, projected) !== undefined;
    }
  }
  const automatic =
    source.hasFields && isAutomaticPointLabel(source.tokens, settings);
  if (text !== "" && !automatic)
    style ??= projectChartStyle(cascadeChartStyle(base, source.bodyStyle));
  return {
    ...(text === "" || automatic ? {} : { text }),
    ...(style === undefined ? {} : { style }),
    mixedStyles,
    decorations,
    staticFieldFallback: source.hasFields && !automatic,
  };
}

function reportLabelDecoration(
  state: OoxmlTextDecoration | undefined,
  xpath: string,
  ctx: ChartImportContext,
) {
  if (state === undefined || ctx.reportedLabelFallbacks.has(xpath)) return;
  const before = ctx.diagnostics.length;
  reportOoxmlTextDecorationLoss(
    state,
    { ...ctx.location, xpath },
    ctx.diagnostics,
  );
  if (ctx.diagnostics.length > before) ctx.reportedLabelFallbacks.add(xpath);
}

function applyPointLabelText(
  kind: ChartKind,
  source: ImportedPointLabelText,
  settings: ChartDataLabelSettings,
  baseStyle: NativeChartTextStyle,
  baseline: ChartDataLabelSettings | false | undefined,
  ctx: ChartImportContext,
  point?: PointLabelData,
): ChartDataLabelSettings {
  const effective = mergeDataLabels(baseline, settings) || {};
  const { text, style, mixedStyles, staticFieldFallback, decorations } =
    "resolved" in source
      ? source.resolved
      : resolvePointLabelText(source, baseStyle, effective, point);

  function reportFallback(
    preferredMechanism: string,
    selectedFallback: string,
    retainedAs: string,
  ) {
    const key = `${source.xpath}:${preferredMechanism}`;
    if (ctx.reportedLabelFallbacks.has(key)) return;
    ctx.reportedLabelFallbacks.add(key);
    ctx.diagnostics.push({
      code: "compatibility-fallback",
      category: "unsupported",
      disposition: "fallback",
      location: { ...ctx.location, xpath: source.xpath },
      preferredMechanism,
      selectedFallback,
      loss: { lost: "native-mechanism", retainedAs },
    });
  }
  if (text !== undefined || hasAutomaticDataLabels(kind, effective)) {
    if (decorations.length === 0)
      reportLabelDecoration(baseStyle.decoration, source.xpath, ctx);
    for (const { xpath, state } of decorations)
      reportLabelDecoration(state, xpath, ctx);
  }
  if (mixedStyles)
    reportFallback(
      "mixed chart data label text styles",
      "first visible run style",
      "uniform chart data label style",
    );
  if (staticFieldFallback)
    reportFallback(
      "dynamic chart data label fields",
      "static chart data label text",
      "static chart data label text",
    );
  return {
    ...settings,
    ...(text === undefined ? {} : { text }),
    ...(style === undefined ? {} : { style }),
  };
}

function readDataLabelFlag(
  cursor: XmlElementCursor,
  name: string,
): boolean | undefined {
  return readBoolVal(cursor.child(C_NS, name), true);
}

/** Drops point-label layout, which the editable chart model cannot represent. */
function omitPointLabelLayout(
  layout: XmlElementCursor | undefined,
  ctx: ChartImportContext,
): void {
  if (layout === undefined || layout.ignoreEmptyChild(C_NS, "manualLayout"))
    return;
  const manual = layout.child(C_NS, "manualLayout");
  if (manual === undefined) return;
  ctx.diagnostics.push({
    code: "unsupported-mechanism",
    category: "unsupported",
    disposition: "omitted",
    location: { ...ctx.location, xpath: manual.xpath },
    namespaceUri: manual.namespaceUri,
    localName: manual.localName,
    mechanismHint: "manualLayout",
  });
  manual.suppressUnconsumed();
}

function readDataLabelSettingsBody(
  cursor: XmlElementCursor,
  kind: ChartKind,
  ctx: ChartImportContext,
  isPointLevel: boolean,
  stacking?: ChartStacking,
): {
  readonly settings: ChartDataLabelSettings;
  readonly categoryFlags?: NativeCategoryFlags;
  readonly rawStyle?: NativeChartTextStyle;
} {
  const numFmtCursor = cursor.child(C_NS, "numFmt");
  let numberFormat: string | undefined;
  if (numFmtCursor !== undefined) {
    const code = numFmtCursor.attr("formatCode");
    const slRaw = numFmtCursor.attr("sourceLinked");
    if (
      code !== undefined &&
      code.trim() !== "" &&
      (slRaw === "0" || slRaw === "false" || code !== "General")
    ) {
      numberFormat = code;
    }
    consumeSubtree(numFmtCursor);
  }

  const spPr = readChartSpPr(cursor, ctx);
  if (spPr !== undefined) consumeSubtree(spPr);
  const txPr = cursor.child(C_NS, "txPr");
  const rawStyle =
    txPr === undefined ? undefined : readChartTextProperties(txPr, ctx);

  const dLblPos = cursor.child(C_NS, "dLblPos");
  let position: ChartDataLabelPosition | undefined;
  if (dLblPos !== undefined) {
    const parsed = DLblPosSchema.safeParse(dLblPos.attrsObject(["val"]));
    if (parsed.success) {
      const mapped = chartDataLabelPositionFromNative[parsed.data.val];
      if (
        mapped !== undefined &&
        allowedDataLabelPositionsForKind(kind, stacking).includes(mapped)
      ) {
        position = mapped;
      }
    }
  }

  const legendKey = cursor.child(C_NS, "showLegendKey");
  if (legendKey !== undefined) consumeSubtree(legendKey);

  const showVal = readDataLabelFlag(cursor, "showVal");
  const showCatName = readDataLabelFlag(cursor, "showCatName");
  const showSerName = readDataLabelFlag(cursor, "showSerName");
  const showPercent = readDataLabelFlag(cursor, "showPercent");
  const showBubbleSize = cursor.child(C_NS, "showBubbleSize");
  if (showBubbleSize !== undefined) consumeSubtree(showBubbleSize);

  const sepCursor = cursor.child(C_NS, "separator");
  const separator =
    sepCursor !== undefined && sepCursor.textContent.length > 0
      ? sepCursor.textContent
      : undefined;

  const showLeaderLines = readDataLabelFlag(cursor, "showLeaderLines");
  const leaderLinesCursor = cursor.child(C_NS, "leaderLines");
  let leaderLineStyle: ChartLine | undefined;
  if (leaderLinesCursor !== undefined) {
    const lSpPr = readChartSpPr(leaderLinesCursor, ctx);
    if (lSpPr !== undefined) {
      leaderLineStyle = readLineFromSpPr(lSpPr).line;
      consumeSubtree(lSpPr);
    }
    consumeSubtree(leaderLinesCursor);
  }

  let showDataLabelsRange: boolean | undefined;
  const extLst = cursor.child(C_NS, "extLst");
  if (extLst !== undefined) {
    for (const ext of extLst.children(C_NS, "ext")) {
      if (isPointLevel) {
        omitPointLabelLayout(ext.child(C15_NS, "layout"), ctx);
      }
      const uri = ext.attr("uri");
      if (uri === C15_DLBL_RANGE_FLAG_EXT_URI) {
        const flag = ext.child(C15_NS, "showDataLabelsRange");
        showDataLabelsRange = readBoolVal(flag, true);
        consumeSubtree(ext);
      } else if (
        uri === "{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" ||
        uri === "{0b15fc19-7d7d-44ad-8c2d-2c3a37ce22c3}" ||
        uri === C16_UNIQUE_ID_EXT_URI
      ) {
        consumeSubtree(ext);
      } else {
        // Check for c15 WPS leaderLines/layout boilerplate inside dLbls/extLst
        const hasC15 =
          directElementChild(ext.element, C15_NS, "layout") !== undefined ||
          directElementChild(ext.element, C15_NS, "showLeaderLines") !==
            undefined ||
          directElementChild(ext.element, C15_NS, "leaderLines") !==
            undefined ||
          directElementChild(ext.element, C15_NS, "showDataLabelsRange") !==
            undefined;
        if (hasC15) {
          consumeSubtree(ext);
        }
      }
    }
  }

  // Consume any remaining c15 elements directly inside dLbls if WPS emitted them directly
  for (const rem of cursor.remainingElementChildren()) {
    if (rem.namespaceUri === C15_NS) {
      consumeSubtree(rem);
    }
  }

  const xValue =
    kind === "scatter" || kind === "bubble" ? showCatName : undefined;
  const value = showVal;
  const percent = isCircularKind(kind) ? showPercent : undefined;
  const seriesName = showSerName;

  const settings: ChartDataLabelSettings = {
    ...(value === undefined ? {} : { value }),
    ...(percent === undefined ? {} : { percent }),
    ...(xValue === undefined ? {} : { xValue }),
    ...(seriesName === undefined ? {} : { seriesName }),
    ...(separator === undefined ? {} : { separator }),
    ...(position === undefined ? {} : { position }),
    ...(numberFormat === undefined ? {} : { numberFormat }),
  };
  const leaderLines =
    !isPointLevel && isCircularKind(kind)
      ? (leaderLineStyle ?? showLeaderLines)
      : undefined;

  return {
    ...(kind === "scatter" || kind === "bubble"
      ? {}
      : {
          categoryFlags: {
            ...(showCatName === undefined ? {} : { name: showCatName }),
            ...(showDataLabelsRange === undefined
              ? {}
              : { range: showDataLabelsRange }),
          },
        }),
    settings: {
      ...settings,
      ...(leaderLines === undefined ? {} : { leaderLines }),
    },
    ...(rawStyle === undefined ? {} : { rawStyle }),
  };
}

export function readDataLabelsElement(
  dLblsCursor: XmlElementCursor,
  kind: ChartKind,
  isGroupLevel: boolean,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
  group?: ImportedDataLabelsResult,
  categoryRange = false,
  stacking?: ChartStacking,
): ImportedDataLabelsResult {
  const pointLabels = new Map<number, ImportedPointLabel>();
  const inheritedLabels = group?.dataLabels;
  const del = readBoolVal(dLblsCursor.child(C_NS, "delete"), true);
  const {
    settings: body,
    categoryFlags,
    rawStyle,
  }: ReturnType<typeof readDataLabelSettingsBody> = del === true
    ? { settings: {} }
    : readDataLabelSettingsBody(dLblsCursor, kind, ctx, false, stacking);
  const category = isGroupLevel
    ? categoryLabelOverride(mergeCategoryFlags(categoryRange, categoryFlags))
    : undefined;
  const settings = category === undefined ? body : { ...body, category };
  const nativeCategory = categoryFlags === undefined ? {} : { categoryFlags };
  const dataLabelsStyle = diffNativeChartStyle(rawStyle, inheritedChartStyle);
  const style = rawStyle === undefined ? {} : { style: rawStyle };

  for (const dLbl of dLblsCursor.children(C_NS, "dLbl")) {
    const idx = readIntVal(dLbl.child(C_NS, "idx"));
    if (idx === undefined) {
      consumeSubtree(dLbl);
      continue;
    }
    if (readBoolVal(dLbl.child(C_NS, "delete"), true) === true) {
      pointLabels.set(idx, { settings: false, xpath: dLbl.xpath });
      consumeSubtree(dLbl);
      continue;
    }
    omitPointLabelLayout(dLbl.child(C_NS, "layout"), ctx);
    const local = readDataLabelSettingsBody(dLbl, kind, ctx, true, stacking);
    const tx = dLbl.child(C_NS, "tx");
    let source: ImportedPointLabelText | undefined;
    if (tx !== undefined) {
      source = readPointLabelText(tx, kind, ctx);
      // Shared point text needs its series baseline, while fields also need the point data.
      if (!isGroupLevel && !source.hasFields) {
        const groupPoint =
          del === true || inheritedLabels === false
            ? undefined
            : group?.pointLabels.get(idx);
        const parent = cascadeChartStyle(inheritedChartStyle, rawStyle);
        const pointStyle = cascadeChartStyle(
          cascadeChartStyle(parent, groupPoint?.style),
          local.rawStyle,
        );
        source = {
          xpath: source.xpath,
          hasFields: false,
          resolved: resolvePointLabelText(source, pointStyle, local.settings),
        };
      }
    }
    pointLabels.set(idx, {
      xpath: dLbl.xpath,
      settings: local.settings,
      ...(local.categoryFlags === undefined
        ? {}
        : { categoryFlags: local.categoryFlags }),
      ...(local.rawStyle === undefined ? {} : { style: local.rawStyle }),
      ...(source === undefined ? {} : { source }),
    });
    consumeSubtree(dLbl);
  }

  if (del === true) {
    consumeSubtree(dLblsCursor);
    return { dataLabels: false, pointLabels };
  }

  // At group level, an all-false boilerplate <c:dLbls> (e.g. PowerPoint/WPS default)
  // represents no authored group dataLabels unless a visible flag or explicit format/position/style is set.
  const hasAnyEnabledOrCustomized =
    settings.value === true ||
    settings.percent === true ||
    settings.category === true ||
    settings.xValue === true ||
    settings.seriesName === true ||
    settings.separator !== undefined ||
    settings.numberFormat !== undefined ||
    settings.position !== undefined ||
    settings.leaderLines !== undefined ||
    dataLabelsStyle !== undefined;

  if (isGroupLevel && !hasAnyEnabledOrCustomized) {
    return { pointLabels, ...style, ...nativeCategory };
  }

  const flags: Partial<Record<ChartDataLabelField, boolean>> = {};
  for (const field of chartDataLabelFieldOrder) {
    const enabled = settings[field];
    if (
      enabled !== undefined &&
      (enabled || (inheritedLabels && inheritedLabels[field] === true))
    ) {
      flags[field] = enabled;
    }
  }
  const normalized: ChartDataLabelSettings = {
    ...flags,
    ...(dataLabelsStyle === undefined ? {} : { style: dataLabelsStyle }),
    ...(settings.separator === undefined
      ? {}
      : { separator: settings.separator }),
    ...(settings.position === undefined ? {} : { position: settings.position }),
    ...(settings.numberFormat === undefined
      ? {}
      : { numberFormat: settings.numberFormat }),
    ...(settings.leaderLines === undefined
      ? {}
      : { leaderLines: settings.leaderLines }),
  };

  return {
    ...(Object.keys(normalized).length > 0 ? { dataLabels: normalized } : {}),
    pointLabels,
    ...nativeCategory,
    ...style,
  };
}

function diffPointDataLabels(
  pointLabels: false | ChartDataLabelSettings | undefined,
  seriesLabels: false | ChartDataLabelSettings | undefined,
  seriesStyle: ChartTextStyle,
): false | ChartDataLabelSettings | undefined {
  if (!pointLabels) return pointLabels;
  const { style, text } = pointLabels;
  const seriesSettings = seriesLabels || undefined;
  const styleDiff = diffChartTextStyle(style, seriesStyle);
  const out: Record<string, unknown> =
    styleDiff === undefined ? {} : { style: styleDiff };
  // A native custom label supplies its own text even when Office requires a display flag.
  if (text === undefined) {
    for (const field of chartDataLabelFieldOrder) {
      const enabled = pointLabels[field];
      if (
        enabled === true ||
        (enabled === false && seriesSettings?.[field] === true)
      ) {
        out[field] = enabled;
      }
    }
  } else {
    out.text = text;
  }
  for (const field of ["position", "numberFormat", "separator"] as const) {
    const value = pointLabels[field];
    if (value !== undefined && value !== seriesSettings?.[field]) {
      out[field] = value;
    }
  }
  return Object.keys(out).length === 0 ? undefined : out;
}

export function readEffectivePointLabels(
  kind: ChartKind,
  group: ImportedDataLabelsResult | undefined,
  series: ImportedDataLabelsResult | undefined,
  pointCount: number,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  seriesXpath: string,
  pointData: (index: number) => PointLabelData,
  ctx: ChartImportContext,
  categoryRange = false,
): ReadonlyMap<number, false | ChartDataLabelSettings> {
  const result = new Map<number, false | ChartDataLabelSettings>();
  const baseline = mergeDataLabels(group?.dataLabels, series?.dataLabels);
  const useGroup = series?.dataLabels !== false && group?.dataLabels !== false;
  const parentFlags = mergeCategoryFlags(
    categoryRange,
    useGroup ? group?.categoryFlags : undefined,
    series?.categoryFlags,
  );
  const indexes = new Set([
    ...(useGroup ? (group?.pointLabels.keys() ?? []) : []),
    ...(series?.pointLabels.keys() ?? []),
  ]);
  const seriesStyle = cascadeChartStyle(inheritedChartStyle, series?.style);
  const publicSeriesStyle = projectChartStyle(seriesStyle);
  let defaultCount = pointCount;
  for (const index of indexes) {
    if (
      useGroup &&
      !series?.pointLabels.has(index) &&
      (index < 0 || index >= pointCount)
    )
      continue;
    // Native group point settings apply before the per-series point overrides.
    const groupPoint = useGroup ? group?.pointLabels.get(index) : undefined;
    const seriesPoint = series?.pointLabels.get(index);
    let settings = mergeDataLabels(groupPoint?.settings, seriesPoint?.settings);
    const inRange = index >= 0 && index < pointCount;
    if (inRange) defaultCount -= 1;
    if (settings) {
      const category = categoryLabelOverride(
        mergeCategoryFlags(
          categoryRange,
          groupPoint?.categoryFlags,
          seriesPoint?.categoryFlags,
        ),
        parentFlags,
        baseline ? baseline.category : undefined,
      );
      const pointStyle = cascadeChartStyle(
        cascadeChartStyle(seriesStyle, groupPoint?.style),
        seriesPoint?.style,
      );
      settings = {
        ...settings,
        ...(category === undefined ? {} : { category }),
        style: projectChartStyle(pointStyle),
      };
      const source = seriesPoint?.source ?? groupPoint?.source;
      if (source !== undefined && inRange) {
        settings = applyPointLabelText(
          kind,
          source,
          settings,
          pointStyle,
          baseline,
          ctx,
          source.hasFields ? pointData(index) : undefined,
        );
      } else if (
        inRange &&
        hasVisibleDataLabels(kind, mergeDataLabels(baseline, settings))
      ) {
        reportLabelDecoration(
          pointStyle.decoration,
          (seriesPoint ?? groupPoint)!.xpath,
          ctx,
        );
      }
    }
    const point = diffPointDataLabels(settings, baseline, publicSeriesStyle);
    if (point !== undefined) result.set(index, point);
  }
  if (defaultCount > 0 && hasVisibleDataLabels(kind, baseline)) {
    reportLabelDecoration(seriesStyle.decoration, seriesXpath, ctx);
  }
  return result;
}

export function readSeriesTrendlines(
  serCursor: XmlElementCursor,
  kind: ChartKind,
  stacking: "stacked" | "percent" | undefined,
  pointCount: number,
  fitPoints: readonly { readonly x: number; readonly y: number }[],
  inheritedStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
): readonly ChartTrendline[] | undefined {
  const nodes = serCursor.children(C_NS, "trendline");
  if (nodes.length === 0) return undefined;
  const supported = !isCircularKind(kind) && stacking === undefined;
  const result: ChartTrendline[] = [];

  for (const tl of nodes) {
    const nameEl = tl.child(C_NS, "name");
    const name = nameEl?.textContent;
    if (nameEl !== undefined) consumeSubtree(nameEl);

    const spPr = readChartSpPr(tl, ctx);
    const line = spPr === undefined ? undefined : readLineFromSpPr(spPr).line;
    if (spPr !== undefined) consumeSubtree(spPr);

    const typeRaw = readValAttr(tl.child(C_NS, "trendlineType"));
    const type =
      typeRaw === undefined ? undefined : chartTrendlineTypeFromNative[typeRaw];

    const order = readIntVal(tl.child(C_NS, "order"));
    const period = readIntVal(tl.child(C_NS, "period"));
    const rawForward = readFloatVal(tl.child(C_NS, "forward"));
    const rawBackward = readFloatVal(tl.child(C_NS, "backward"));
    const rawIntercept = readFloatVal(tl.child(C_NS, "intercept"));
    const displayRSquared = readBoolVal(tl.child(C_NS, "dispRSqr"));
    const displayEquation = readBoolVal(tl.child(C_NS, "dispEq"));
    const labelNode = tl.child(C_NS, "trendlineLbl");
    let label: ChartTrendline["label"];
    if (labelNode !== undefined) {
      const format = labelNode.child(C_NS, "numFmt");
      const numberFormat = format?.attr("formatCode");
      if (format !== undefined) consumeSubtree(format);
      const labelSpPr = readChartSpPr(labelNode, ctx);
      if (labelSpPr !== undefined) consumeSubtree(labelSpPr);
      const txPr = labelNode.child(C_NS, "txPr");
      const textStyle =
        txPr === undefined ? {} : readChartTextProperties(txPr, ctx);
      const tx = labelNode.child(C_NS, "tx");
      const content =
        tx === undefined ? undefined : readPointLabelText(tx, kind, ctx);
      const text = content?.tokens.map((token) => token.text).join("");
      const style = diffNativeChartStyle(
        cascadeChartStyle(
          textStyle,
          content?.tokens.find((token) => token.text !== "")?.style,
        ),
        inheritedStyle,
      );
      label = {
        ...(text ? { text } : {}),
        ...(numberFormat ? { numberFormat } : {}),
        ...(style === undefined ? {} : { style }),
      };
      consumeSubtree(labelNode);
    }
    consumeSubtree(tl);

    if (!supported || type === undefined) continue;

    const validForecast = (value: number | undefined): number | undefined => {
      if (value === undefined || !Number.isFinite(value) || value <= 0) {
        return undefined;
      }
      if (
        kind !== "scatter" &&
        kind !== "bubble" &&
        Math.abs(value * 2 - Math.round(value * 2)) > 1e-9
      ) {
        return undefined;
      }
      return value;
    };
    const forward = validForecast(rawForward);
    const backward = validForecast(rawBackward);
    const baseFields = {
      ...(name ? { name } : {}),
      ...(label === undefined ? {} : { label }),
      ...(line === undefined ? {} : { line }),
      ...(forward === undefined ? {} : { forward }),
      ...(backward === undefined ? {} : { backward }),
    };

    if (type === "movingAverage") {
      if (
        period !== undefined &&
        period >= 2 &&
        period <= 255 &&
        period < pointCount
      ) {
        result.push({ ...baseFields, type: "movingAverage", period });
      }
      continue;
    }

    const displayFields = {
      ...baseFields,
      ...(displayEquation === undefined ? {} : { displayEquation }),
      ...(displayRSquared === undefined ? {} : { displayRSquared }),
    };

    if (type === "polynomial") {
      if (order !== undefined && order >= 2 && order <= 6) {
        result.push({
          ...displayFields,
          type: "polynomial",
          order,
          ...(rawIntercept === undefined ? {} : { intercept: rawIntercept }),
        });
      }
      continue;
    }

    if (type === "logarithmic") {
      if (!fitPoints.some(({ x }) => x <= 0)) {
        result.push({ ...displayFields, type: "logarithmic" });
      }
      continue;
    }

    if (type === "exponential") {
      if (!fitPoints.some(({ y }) => y <= 0)) {
        result.push({
          ...displayFields,
          type: "exponential",
          ...(rawIntercept === undefined ? {} : { intercept: rawIntercept }),
        });
      }
      continue;
    }

    if (type === "power") {
      if (!fitPoints.some(({ x, y }) => x <= 0 || y <= 0)) {
        result.push({ ...displayFields, type: "power" });
      }
      continue;
    }

    // linear
    result.push({
      ...displayFields,
      type: "linear",
      ...(rawIntercept === undefined ? {} : { intercept: rawIntercept }),
    });
  }

  return result.length === 0 ? undefined : result;
}

function alignErrorBarValues(
  values: readonly (number | null)[],
  pointCount: number,
): readonly (number | null)[] {
  return Array.from({ length: pointCount }, (_, idx) => {
    const v = values[idx];
    return v !== undefined && v !== null && Number.isFinite(v) && v >= 0
      ? v
      : null;
  });
}

export function readSingleErrorBars(
  errCursor: XmlElementCursor,
  pointCount: number,
  ctx: ChartImportContext,
): { readonly direction: "x" | "y"; readonly bars?: ChartErrorBars } {
  const errDirRaw = readValAttr(errCursor.child(C_NS, "errDir"));
  const direction: "x" | "y" = errDirRaw === "x" ? "x" : "y";

  const includeParsed = ErrBarTypeSchema.safeParse(
    errCursor.child(C_NS, "errBarType")?.attrsObject(["val"]) ?? {},
  );
  const include: ChartErrorBarInclude = includeParsed.success
    ? includeParsed.data.val
    : "both";

  const errValTypeRaw = readValAttr(errCursor.child(C_NS, "errValType"));
  const barType =
    errValTypeRaw === undefined
      ? undefined
      : chartErrorBarValueTypeFromNative[errValTypeRaw];

  const noEndCap = readBoolVal(errCursor.child(C_NS, "noEndCap"));
  // Office stores noEndCap="0" for its default capped error bar; only noEndCap="1" is an
  // explicit author choice that must survive a roundtrip.
  const endCap = noEndCap === true ? false : undefined;

  const plusCursor = errCursor.child(C_NS, "plus");
  const rawPlus =
    plusCursor === undefined ? undefined : readNumericDataSource(plusCursor);
  if (plusCursor !== undefined) consumeSubtree(plusCursor);

  const minusCursor = errCursor.child(C_NS, "minus");
  const rawMinus =
    minusCursor === undefined ? undefined : readNumericDataSource(minusCursor);
  if (minusCursor !== undefined) consumeSubtree(minusCursor);

  const val = readFloatVal(errCursor.child(C_NS, "val"));

  const spPr = readChartSpPr(errCursor, ctx);
  const line = spPr === undefined ? undefined : readLineFromSpPr(spPr).line;
  if (spPr !== undefined) consumeSubtree(spPr);

  consumeSubtree(errCursor);

  if (barType === undefined) return { direction };

  const styleFields = {
    ...(endCap === undefined ? {} : { endCap }),
    ...(line === undefined ? {} : { line }),
  };

  if (barType === "standardError") {
    return {
      direction,
      bars: {
        ...styleFields,
        type: "standardError",
        ...(include === "both" ? {} : { include }),
      },
    };
  }

  if (barType === "custom") {
    const plus =
      rawPlus === undefined
        ? undefined
        : alignErrorBarValues(rawPlus, pointCount);
    const minus =
      rawMinus === undefined
        ? undefined
        : alignErrorBarValues(rawMinus, pointCount);

    let custom: ChartCustomErrorBars | undefined;
    if (include === "plus" && plus !== undefined) {
      custom = { ...styleFields, type: "custom", include: "plus", plus };
    } else if (include === "minus" && minus !== undefined) {
      custom = { ...styleFields, type: "custom", include: "minus", minus };
    } else if (plus !== undefined && minus !== undefined) {
      custom = { ...styleFields, type: "custom", include: "both", plus, minus };
    }
    return { direction, ...(custom === undefined ? {} : { bars: custom }) };
  }

  if (val === undefined || !Number.isFinite(val) || val < 0) {
    return { direction };
  }
  return {
    direction,
    bars: {
      ...styleFields,
      type: barType,
      value: val,
      ...(include === "both" ? {} : { include }),
    },
  };
}

export function readCategoryErrorBars(
  serCursor: XmlElementCursor,
  kind: Exclude<ChartKind, "scatter">,
  pointCount: number,
  ctx: ChartImportContext,
): ChartErrorBars | undefined {
  const nodes = serCursor.children(C_NS, "errBars");
  if (nodes.length === 0) return undefined;
  let result: ChartErrorBars | undefined;
  for (const node of nodes) {
    const parsed = readSingleErrorBars(node, pointCount, ctx);
    if (!isCircularKind(kind) && result === undefined) {
      result = parsed.bars;
    }
  }
  return result;
}

export function readSeriesDataLabelRange(
  serCursor: XmlElementCursor,
  ctx: ChartImportContext,
): StringDataSourceResult | undefined {
  let datalabelsRange: StringDataSourceResult | undefined;
  const extLst = serCursor.child(C_NS, "extLst");
  if (extLst !== undefined) {
    for (const ext of extLst.children(C_NS, "ext")) {
      const uri = ext.attr("uri");
      const inverted = ext.child(C14_NS, "invertSolidFillFmt");
      if (inverted !== undefined) {
        ctx.diagnostics.push({
          code: "unsupported-mechanism",
          category: "unsupported",
          disposition: "omitted",
          location: { ...ctx.location, xpath: inverted.xpath },
          namespaceUri: C14_NS,
          localName: inverted.localName,
          mechanismHint: "chart-inverted-fill",
        });
        inverted.suppressUnconsumed();
      }
      if (uri === C15_CAT_RANGE_EXT_URI) {
        const range = ext.child(C15_NS, "datalabelsRange");
        if (range !== undefined) {
          const f = range.child(C15_NS, "f");
          const formula = f?.textContent;
          if (f !== undefined) consumeSubtree(f);
          const cache = range.child(C15_NS, "dlblRangeCache");
          if (cache !== undefined) {
            datalabelsRange = {
              ...(formula === undefined ? {} : { formula }),
              values: readStringCacheOrLit(cache),
            };
          }
          consumeSubtree(range);
        }
        consumeSubtree(ext);
      } else if (uri === C16_UNIQUE_ID_EXT_URI) {
        consumeSubtree(ext);
      }
    }
  }
  return datalabelsRange;
}

export function reportInvalidGroupPointLabelIndexes(
  labels: XmlElementCursor | undefined,
  pointCount: number,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): void {
  for (const label of labels?.children(C_NS, "dLbl") ?? []) {
    const idx = label.child(C_NS, "idx");
    const value = readIntVal(idx);
    if (
      idx === undefined ||
      (value !== undefined && value >= 0 && value < pointCount)
    )
      continue;
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: { ...location, xpath: `${idx.xpath}/@val` },
      attributeOrElement: "c:idx/@val",
      rawValue: idx.attr("val"),
    });
  }
}

export function narrowGroupDataLabels<const P extends ChartDataLabelPosition>(
  labels: false | ChartDataLabelSettings | undefined,
  allowedPositions: readonly P[],
): false | ChartDataLabels<P> | undefined {
  if (labels === undefined || labels === false) return labels;
  const { position, xValue: _xValue, ...rest } = labels;
  if (
    position !== undefined &&
    (allowedPositions as readonly string[]).includes(position)
  ) {
    return { ...rest, position: position as P };
  }
  return rest;
}

export function trimSeriesPointsToLength<T>(
  points: Readonly<Record<number, T>> | undefined,
  pointCount: number,
  chartLocation: ImportLocation,
  diagnostics: ImportDiagnostic[],
): Readonly<Record<number, T>> | undefined {
  if (points === undefined) return undefined;
  const trimmed: Record<number, T> = {};
  for (const [rawKey, value] of Object.entries(points)) {
    const idx = Number(rawKey);
    if (!Number.isSafeInteger(idx) || idx < 0 || idx >= pointCount) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: chartLocation,
        attributeOrElement: "c:dPt/@idx",
        rawValue: rawKey,
      });
      continue;
    }
    trimmed[idx] = value;
  }
  return Object.keys(trimmed).length === 0 ? undefined : trimmed;
}

export function alignCustomErrorBars(
  errorBars: ChartErrorBars | undefined,
  pointCount: number,
): ChartErrorBars | undefined {
  if (errorBars === undefined || errorBars.type !== "custom") {
    return errorBars;
  }
  const plus =
    errorBars.plus === undefined
      ? undefined
      : alignErrorBarValues(errorBars.plus, pointCount);
  const minus =
    errorBars.minus === undefined
      ? undefined
      : alignErrorBarValues(errorBars.minus, pointCount);
  if (errorBars.include === "plus" && plus !== undefined) {
    return { ...errorBars, plus };
  }
  if (errorBars.include === "minus" && minus !== undefined) {
    return { ...errorBars, minus };
  }
  if (
    errorBars.include === "both" &&
    plus !== undefined &&
    minus !== undefined
  ) {
    return { ...errorBars, plus, minus };
  }
  return undefined;
}

export function filterValidTrendlines(
  trendlines: readonly ChartTrendline[] | undefined,
  pointCount: number,
): readonly ChartTrendline[] | undefined {
  if (trendlines === undefined) return undefined;
  const kept = trendlines.filter(
    (item) => item.type !== "movingAverage" || item.period < pointCount,
  );
  return kept.length === 0 ? undefined : kept;
}

export type GroupImportAxes = {
  readonly dateOffset: number;
  readonly dateAxisIds: ReadonlySet<number>;
  readonly axisNameById: ReadonlyMap<number, string>;
  readonly sharedDomainByCatAxis: ReadonlyMap<number, readonly string[]>;
  readonly chartLocation: ImportLocation;
  readonly diagnostics: ImportDiagnostic[];
};

export function readGroupHeader(groupCursor: XmlElementCursor) {
  return {
    xpath: groupCursor.xpath,
    varyColors: readBoolVal(groupCursor.child(C_NS, "varyColors"), true),
    axisIds: groupCursor.children(C_NS, "axId").map(readIntVal),
  };
}
