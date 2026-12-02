import { chartGroupSchema } from "./chart-schemas.ts";
import { supportsBlankValues } from "./blank-values.ts";
import { z } from "zod";

import {
  attachDeferredSlideLink,
  readClickLink,
  type ClickLinkReadResult,
} from "#/capabilities/shared/identity.ts";
import {
  emitPlaceholderUnbindDiagnostic,
  isPlaceholderGraphicFrameElement,
  readNvPrPlaceholder,
  readPlaceholderFrameBox,
  resolvePlaceholderImportClaim,
} from "#/capabilities/shared/placeholder-import.ts";
import {
  colorMapSchema,
  schemeColorNameSchema,
  type ColorValue,
  type HexColor,
  type NativePlaceholderRef,
  type SchemeColorName,
} from "#/kernel/capability.ts";
import { readDrawingParagraphLayout } from "#/kernel/pptx-read/drawing-list-import.ts";
import {
  A_NS,
  C_NS,
  hexRgb6Schema,
  MC_NS,
  ooxmlBoolSchema,
  ooxmlIntSchema,
  ooxmlListLevelSchema,
  ooxmlNonNegativeIntSchema,
  ooxmlPositiveFixedAngleSchema,
  ooxmlPositiveLineWidthEmuSchema,
  ooxmlWritableExtentEmuSchema,
  P_NS,
  cascadeOoxmlTextDecoration,
  type OoxmlTextDecoration,
  projectOoxmlTextDecoration,
  reportOoxmlTextDecorationLoss,
  readDrawingColor,
  readOoxmlRunAttrStyles,
  readOoxmlTextDecoration,
  readRunFillAndStroke,
  readRunFontSlots,
  REL_CHART,
  readPartThemeOverride,
  R_NS,
  XmlElementCursor,
  emuToPx,
  parseXmlPart,
  resolvePartPath,
  type ImportDiagnostic,
  type ImportLocation,
  type ShapeTreeImportContext,
  type ShapeTreeImportHandler,
  type ShapeTreeImportOutcome,
} from "#/kernel/pptx-read/index.ts";

import { createChartNode } from "./chart-declaration.ts";
import { readChartFill } from "./chart-fill.ts";
import {
  chartAxisPositionFromNative,
  chartDataLabelFieldOrder,
  chartDataLabelPositionFromNative,
  defaultChartDataLabelSeparator,
  type ChartDataLabelField,
  chartErrorBarValueTypeFromNative,
  chartLegendPositionFromNative,
  chartLineDashFromNative,
  chartTrendlineTypeFromNative,
  hasAutomaticDataLabels,
  hasVisibleDataLabels,
  hasVisibleSeriesDataLabels,
  mergeDataLabels,
} from "./chart-labels.ts";
import { formatChartNumber } from "./chart-number-format.ts";
import type {
  ChartFrameLayout,
  ChartLegendEntryConfig,
  ChartAxes,
  ChartAxis,
  ChartAxisCrossing,
  ChartAxisPosition,
  ChartCustomErrorBars,
  ChartDataLabelPosition,
  ChartDataLabelSettings,
  ChartDataLabels,
  ChartDisplayBlanksAs,
  ChartErrorBarInclude,
  ChartErrorBars,
  ChartGroup,
  ChartKind,
  ChartLine,
  ChartLineDash,
  ChartMarker,
  ChartPoint,
  ChartProps,

  ChartTextStyle,
  ChartTickLabelPosition,
  ChartTickMark,
  ChartTitle,
  ChartTrendline,
  ScatterChartPoint,
  ScatterChartSeries,
  ScatterDataLabels,
  ScatterErrorBars,
  ScatterLine,
} from "./chart-schemas.ts";

const C14_NS = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
const C15_NS = "http://schemas.microsoft.com/office/drawing/2012/chart";
const WPS_ET_NS = "https://web.wps.cn/et/2018/main";

const C15_CAT_RANGE_EXT_URI = "{02D57815-91ED-43cb-92C2-25804820EDAC}";
const C15_DLBL_RANGE_FLAG_EXT_URI = "{CE6537A1-D6FC-4f65-9D91-7224C49458BB}";
const C16_UNIQUE_ID_EXT_URI = "{C3380CC4-5D6E-409C-BE32-E72D297353CC}";
const WPS_CHART_PROPS_EXT_URI = "{0b15fc19-7d7d-44ad-8c2d-2c3a37ce22c3}";

const NonVisualIdSchema = z.object({
  id: ooxmlNonNegativeIntSchema,
  name: z.string().optional(),
});

const GraphicDataAttrSchema = z.object({
  uri: z.string().min(1),
});

const OoxmlFloatSchema = z
  .string()
  .transform((value) => Number(value.trim()))
  .refine((value) => Number.isFinite(value));

const SchemeColorSchema = z.object({
  val: schemeColorNameSchema,
});

const BarDirSchema = z.object({ val: z.enum(["col", "bar"]) });
const GroupingSchema = z.object({
  val: z.enum(["clustered", "stacked", "percentStacked", "standard"]),
});
const ScatterStyleSchema = z.object({
  val: z.enum([
    "none",
    "line",
    "lineMarker",
    "marker",
    "smooth",
    "smoothMarker",
  ]),
});
const CrossesSchema = z.object({ val: z.enum(["autoZero", "max", "min"]) });
const TickMarkSchema = z.object({
  val: z.enum(["none", "in", "out", "cross"]),
});
const TickLblPosSchema = z.object({
  val: z.enum(["nextTo", "high", "low", "none"]),
});
const DispBlanksAsSchema = z.object({
  val: z.enum(["gap", "zero", "span"]),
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

/** Side-effect-free predicate matching `<p:graphicFrame>` elements containing DrawingML charts. */
export function isChartGraphicFrame(cursor: XmlElementCursor): boolean {
  const graphic = directElementChild(cursor.element, A_NS, "graphic");
  if (graphic === undefined) return false;
  const graphicData = directElementChild(graphic, A_NS, "graphicData");
  if (graphicData === undefined) return false;
  return graphicData.getAttribute("uri") === C_NS;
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
function consumeSubtree(cursor: XmlElementCursor): void {
  consumeAllAttributes(cursor);
  for (const child of cursor.remainingElementChildren()) {
    consumeSubtree(child);
  }
}

function readValAttr(cursor: XmlElementCursor | undefined): string | undefined {
  return cursor?.attr("val");
}

function readBoolVal(
  cursor: XmlElementCursor | undefined,
  defaultValue?: boolean,
): boolean | undefined {
  if (cursor === undefined) return undefined;
  const raw = readValAttr(cursor);
  if (raw === undefined) return defaultValue;
  const parsed = ooxmlBoolSchema.safeParse(raw);
  return parsed.success ? parsed.data : undefined;
}

function readIntVal(cursor: XmlElementCursor | undefined): number | undefined {
  const raw = readValAttr(cursor);
  if (raw === undefined) return undefined;
  const parsed = ooxmlIntSchema.safeParse(raw);
  return parsed.success ? parsed.data : undefined;
}

function readFloatVal(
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
function readChartSpPr(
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

function consumeBenignChartSpPr(spPr: XmlElementCursor): void {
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

function readLineFromSpPr(spPr: XmlElementCursor): {
  readonly noLine: boolean;
  readonly line?: ChartLine;
} {
  const lnEl = directElementChild(spPr.element, A_NS, "ln");
  if (lnEl === undefined) return { noLine: false };
  if (
    directElementChild(lnEl, A_NS, "noFill") !== undefined &&
    consumeBenignLineElement(spPr)
  ) {
    return { noLine: true };
  }
  const ln = spPr.child(A_NS, "ln")!;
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

function readFrameShape(host: XmlElementCursor, ctx: ChartImportContext) {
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

function readSeriesSpPr(
  spPr: XmlElementCursor,
  ignoreLine: boolean,
): { readonly color?: ColorValue; readonly line?: ChartLine } {
  const solidFill = spPr.child(A_NS, "solidFill");
  const color =
    solidFill === undefined ? undefined : readSolidFillColor(solidFill);
  const { line } = ignoreLine
    ? (consumeBenignLineElement(spPr), { line: undefined })
    : readLineFromSpPr(spPr);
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

type ChartImportContext = {
  readonly reportedLabelFallbacks: Set<string>;
  readonly location: ImportLocation;
  readonly diagnostics: ImportDiagnostic[];
};

type NativeChartTextStyle = Omit<ChartTextStyle, "textDecoration"> & {
  readonly decoration?: OoxmlTextDecoration;
};

/** Keep both native axes until the final chart text position is known. */
function cascadeChartStyle(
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

function projectChartStyle(native: NativeChartTextStyle): ChartTextStyle {
  const { decoration, ...style } = native;
  const textDecoration = projectOoxmlTextDecoration(decoration);
  return {
    ...style,
    ...(textDecoration === undefined ? {} : { textDecoration }),
  };
}

function diffNativeChartStyle(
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

function readChartRunProperties(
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

function readChartTextBodyStyle(cursor: XmlElementCursor): ChartTextStyle {
  let verticalAlign: ChartTextStyle["verticalAlign"];
  const bodyPr = cursor.child(A_NS, "bodyPr");
  if (bodyPr !== undefined) {
    const anchor = bodyPr.attr("anchor");
    if (anchor === "t") verticalAlign = "top";
    else if (anchor === "ctr") verticalAlign = "middle";
    else if (anchor === "b") verticalAlign = "bottom";
    consumeSubtree(bodyPr);
  }

  return verticalAlign === undefined ? {} : { verticalAlign };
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

function readChartParagraphStyle(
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

function readChartTextProperties(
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

function stableJsonEqual(left: unknown, right: unknown): boolean {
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

function normalizeRootChartStyle(
  rawStyle: ChartTextStyle | undefined,
): ChartTextStyle | undefined {
  if (rawStyle === undefined) return undefined;
  const out: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(rawStyle)) {
    if (value === undefined) continue;
    if (key === "fontWeight" && value === "normal") continue;
    if (key === "fontStyle" && value === "normal") continue;
    if (key === "verticalAlign" && value === "top") continue;
    if (key === "textDecoration" && value === "none") continue;
    if (key === "textTransform" && value === "none") continue;
    out[key] = value;
  }
  return Object.keys(out).length === 0 ? undefined : out;
}

function readFrameLayout(
  host: XmlElementCursor,
  box: { width: number; height: number },
  inner = false,
): ChartFrameLayout | undefined {
  const layout = host.child(C_NS, "layout");
  const manual = layout?.child(C_NS, "manualLayout");
  if (manual === undefined) return undefined;
  const target = readValAttr(manual.child(C_NS, "layoutTarget"));
  const xMode = readValAttr(manual.child(C_NS, "xMode"));
  const yMode = readValAttr(manual.child(C_NS, "yMode"));
  const wMode = readValAttr(manual.child(C_NS, "wMode"));
  const hMode = readValAttr(manual.child(C_NS, "hMode"));
  const x = readFloatVal(manual.child(C_NS, "x"));
  const y = readFloatVal(manual.child(C_NS, "y"));
  const w = readFloatVal(manual.child(C_NS, "w"));
  const h = readFloatVal(manual.child(C_NS, "h"));
  consumeSubtree(manual);
  if (
    (inner && target !== undefined && target !== "inner") ||
    (xMode !== undefined && xMode !== "edge") ||
    (yMode !== undefined && yMode !== "edge") ||
    (wMode !== undefined && wMode !== "factor") ||
    (hMode !== undefined && hMode !== "factor") ||
    x === undefined ||
    y === undefined ||
    x < 0 ||
    y < 0 ||
    x >= 1 ||
    y >= 1 ||
    (w !== undefined && w <= 0) ||
    (h !== undefined && h <= 0)
  )
    return undefined;
  const left = x * box.width;
  const top = y * box.height;
  return {
    left,
    top,
    ...(w === undefined
      ? {}
      : { width: Math.min(box.width - left, w * box.width) }),
    ...(h === undefined
      ? {}
      : { height: Math.min(box.height - top, h * box.height) }),
  };
}
function readFloatingFrame(
  host: XmlElementCursor,
  box: { width: number; height: number },
  ctx: ChartImportContext,
) {
  const layout = readFrameLayout(host, box);
  const overlay = readBoolVal(host.child(C_NS, "overlay"), true);
  return {
    ...readFrameShape(host, ctx),
    ...(layout === undefined ? {} : { layout }),
    ...(overlay === undefined ? {} : { overlay }),
  };
}

function readChartTitle(
  titleCursor: XmlElementCursor,
  inheritedStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
  box?: { width: number; height: number },
): ChartTitle | undefined {
  const frame =
    box === undefined ? {} : readFloatingFrame(titleCursor, box, ctx);
  if (box === undefined) {
    const spPr = readChartSpPr(titleCursor, ctx);
    if (spPr !== undefined) consumeBenignChartSpPr(spPr);
  }
  let titleText: string | undefined;
  let richStyle: NativeChartTextStyle | undefined;
  const tx = titleCursor.child(C_NS, "tx");
  if (tx !== undefined) {
    const rich = tx.child(C_NS, "rich");
    if (rich !== undefined) {
      const body = readChartTextBodyStyle(rich);
      let paragraphStyle: NativeChartTextStyle = {};
      let explicitRun: NativeChartTextStyle = {};
      const parts: string[] = [];

      for (const [paraIndex, para] of rich.children(A_NS, "p").entries()) {
        if (paraIndex === 0) {
          paragraphStyle = readChartParagraphStyle(
            para.child(A_NS, "pPr"),
            ctx,
          );
        }

        const runs: string[] = [];
        for (const child of para.remainingElementChildren()) {
          if (child.namespaceUri === A_NS && child.localName === "r") {
            if (paraIndex === 0 && Object.keys(explicitRun).length === 0) {
              const rPr = child.child(A_NS, "rPr");
              if (rPr !== undefined) {
                explicitRun = readChartRunProperties(rPr, ctx);
              }
            }
            const t = child.child(A_NS, "t");
            if (t !== undefined) runs.push(t.textContent);
            consumeSubtree(child);
          } else if (child.namespaceUri === A_NS && child.localName === "br") {
            runs.push("\n");
            consumeSubtree(child);
          } else {
            consumeSubtree(child);
          }
        }
        consumeSubtree(para);
        parts.push(runs.join(""));
      }

      titleText = parts.join("\n");
      consumeSubtree(rich);
      richStyle = {
        ...cascadeChartStyle(paragraphStyle, explicitRun),
        ...body,
      };
    } else {
      const strRef = tx.child(C_NS, "strRef");
      if (strRef !== undefined) {
        const strCache = strRef.child(C_NS, "strCache");
        if (strCache !== undefined) {
          const pts = strCache.children(C_NS, "pt");
          const first = pts[0];
          const v = first?.child(C_NS, "v");
          if (v !== undefined) titleText = v.textContent;
        }
        consumeSubtree(strRef);
      } else {
        const v = tx.child(C_NS, "v");
        if (v !== undefined) titleText = v.textContent;
      }
    }
    consumeSubtree(tx);
  }
  const txPr = titleCursor.child(C_NS, "txPr");
  const txPrStyle =
    txPr === undefined ? undefined : readChartTextProperties(txPr, ctx);
  consumeSubtree(titleCursor);
  if (titleText === undefined || titleText.trim() === "") return undefined;

  const combinedStyle =
    richStyle !== undefined || txPrStyle !== undefined
      ? cascadeChartStyle(txPrStyle, richStyle)
      : undefined;
  const styleDiff = diffNativeChartStyle(combinedStyle, inheritedStyle);
  return styleDiff === undefined && Object.keys(frame).length === 0
    ? titleText
    : {
        text: titleText,
        ...frame,
        ...(styleDiff === undefined ? {} : { style: styleDiff }),
      };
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

function readStringDataSource(
  sourceCursor: XmlElementCursor,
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
    const values =
      numCache === undefined ? [] : readNumericCacheOrLitAsStrings(numCache);
    consumeSubtree(numRef);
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
      const lvls = cache.children(C_NS, "lvl");
      if (ptCount > 0 && lvls.length > 0) {
        const arr = Array.from<string>({ length: ptCount }).fill("");
        for (const pt of lvls[0]!.children(C_NS, "pt")) {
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
    consumeSubtree(multiLvlStrRef);
    return { ...(formula === undefined ? {} : { formula }), values };
  }
  return { values: [] };
}

function readNumericDataSource(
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

function readSeriesName(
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

function readMarkerElement(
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
  const spPr = readChartSpPr(markerCursor, ctx);
  let fill: ColorValue | undefined;
  let line: ChartLine | undefined;
  if (spPr !== undefined) {
    const solidFill = spPr.child(A_NS, "solidFill");
    if (solidFill !== undefined) fill = readSolidFillColor(solidFill);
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
function mergeCategoryFlags(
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

function categoryLabelOverride(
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

type ImportedDataLabelsResult = {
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
            kind === "scatter",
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
    if (parsed.success && kind !== "area" && kind !== "doughnut") {
      const mapped = chartDataLabelPositionFromNative[parsed.data.val];
      if (
        mapped !== undefined &&
        (kind !== "scatter" ||
          ["left", "right", "bottom", "top", "center"].includes(mapped))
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

  const xValue = kind === "scatter" ? showCatName : undefined;
  const value = showVal;
  const percent =
    kind === "pie" || kind === "doughnut" ? showPercent : undefined;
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
    !isPointLevel && (kind === "pie" || kind === "doughnut")
      ? (leaderLineStyle ?? showLeaderLines)
      : undefined;

  return {
    ...(kind === "scatter"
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

function readDataLabelsElement(
  dLblsCursor: XmlElementCursor,
  kind: ChartKind,
  isGroupLevel: boolean,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
  group?: ImportedDataLabelsResult,
  categoryRange = false,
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
    : readDataLabelSettingsBody(dLblsCursor, kind, ctx, false);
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
    const local = readDataLabelSettingsBody(dLbl, kind, ctx, true);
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

function readEffectivePointLabels(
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

function readSeriesTrendlines(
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
  const supported =
    kind !== "pie" && kind !== "doughnut" && stacking === undefined;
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

function readSingleErrorBars(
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

function readCategoryErrorBars(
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
    if (kind !== "pie" && kind !== "doughnut" && result === undefined) {
      result = parsed.bars;
    }
  }
  return result;
}

function readScatterErrorBars(
  serCursor: XmlElementCursor,
  pointCount: number,
  ctx: ChartImportContext,
): ScatterErrorBars | undefined {
  const nodes = serCursor.children(C_NS, "errBars");
  if (nodes.length === 0) return undefined;
  let x: ChartErrorBars | undefined;
  let y: ChartErrorBars | undefined;
  for (const node of nodes) {
    const parsed = readSingleErrorBars(node, pointCount, ctx);
    if (parsed.bars === undefined) continue;
    if (parsed.direction === "x" && x === undefined) x = parsed.bars;
    else if (parsed.direction === "y" && y === undefined) y = parsed.bars;
  }
  if (x === undefined && y === undefined) return undefined;
  return {
    ...(x === undefined ? {} : { x }),
    ...(y === undefined ? {} : { y }),
  };
}

type ImportedCategorySeriesDraft = {
  readonly invertIfNegative?: boolean;
  readonly order: number;
  readonly name: string;
  readonly categories: readonly string[];
  readonly categoryFormula?: string;
  readonly values: readonly (number | null)[];
  readonly color?: ColorValue;
  readonly line?: ChartLine;
  readonly explosion?: number;
  readonly marker?: boolean | ChartMarker;
  readonly smooth?: boolean;
  readonly dataLabels?: false | ChartDataLabelSettings;
  readonly points?: Readonly<Record<number, ChartPoint>>;
  readonly trendlines?: readonly ChartTrendline[];
  readonly errorBars?: ChartErrorBars;
  readonly datalabelsRange?: readonly string[];
};

function readSeriesDataLabelRange(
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

function readSeriesCategoryData(
  ser: XmlElementCursor,
  ctx: ChartImportContext,
) {
  const catCursor = ser.child(C_NS, "cat");
  const categories =
    catCursor === undefined ? { values: [] } : readStringDataSource(catCursor);
  const range = readSeriesDataLabelRange(ser, ctx);
  return {
    categories,
    range,
    categoryRange:
      range?.formula !== undefined && range.formula === categories.formula,
  };
}

function readCategorySeries(
  serCursor: XmlElementCursor,
  kind: Exclude<ChartKind, "scatter">,
  fallbackIndex: number,
  source: ReturnType<typeof readSeriesCategoryData>,
  stacking: "stacked" | "percent" | undefined,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  chartStyle: NativeChartTextStyle | undefined,
  groupLabels: ImportedDataLabelsResult | undefined,
  ctx: ChartImportContext,
): ImportedCategorySeriesDraft {
  const idx = readIntVal(serCursor.child(C_NS, "idx")) ?? fallbackIndex;
  const order = readIntVal(serCursor.child(C_NS, "order")) ?? idx;
  const nativeName = readSeriesName(serCursor.child(C_NS, "tx"));
  const name = nativeName?.trim() ? nativeName : `Series ${fallbackIndex + 1}`;

  const spPr = readChartSpPr(serCursor, ctx);
  const { color, line } = spPr === undefined ? {} : readSeriesSpPr(spPr, false);

  const bar = kind === "column" || kind === "bar";
  const invertIfNegative = readBoolVal(
    serCursor.child(C_NS, "invertIfNegative"),
    true,
  );

  const markerCursor = serCursor.child(C_NS, "marker");
  const importedMarker =
    markerCursor === undefined
      ? undefined
      : readMarkerElement(markerCursor, ctx);
  const marker = kind === "line" ? importedMarker : undefined;

  const explosionCursor = serCursor.child(C_NS, "explosion");
  const explosionVal = readIntVal(explosionCursor);
  const explosion =
    (kind === "pie" || kind === "doughnut") &&
    explosionVal !== undefined &&
    explosionVal >= 0
      ? explosionVal
      : undefined;

  const pointsRecord: Record<number, ChartPoint> = {};
  for (const dPt of serCursor.children(C_NS, "dPt")) {
    const pointIdx = readIntVal(dPt.child(C_NS, "idx"));
    const inv = readBoolVal(dPt.child(C_NS, "invertIfNegative"), true);
    const bubble3D = dPt.child(C_NS, "bubble3D");
    if (bubble3D !== undefined) consumeSubtree(bubble3D);
    const pMarkerCursor = dPt.child(C_NS, "marker");
    const importedPointMarker =
      pMarkerCursor === undefined
        ? undefined
        : readMarkerElement(pMarkerCursor, ctx);
    const pMarker = kind === "line" ? importedPointMarker : undefined;
    const pExplosionVal = readIntVal(dPt.child(C_NS, "explosion"));
    const pExplosion =
      (kind === "pie" || kind === "doughnut") &&
      pExplosionVal !== undefined &&
      pExplosionVal >= 0
        ? pExplosionVal
        : undefined;
    const pSpPr = readChartSpPr(dPt, ctx);
    const pStyle = pSpPr === undefined ? {} : readSeriesSpPr(pSpPr, false);
    consumeSubtree(dPt);
    if (pointIdx !== undefined && pointIdx >= 0) {
      const pointColor = kind === "area" ? undefined : pStyle.color;
      if (
        pointColor !== undefined ||
        pStyle.line !== undefined ||
        (bar && inv !== undefined) ||
        pMarker !== undefined ||
        pExplosion !== undefined
      ) {
        pointsRecord[pointIdx] = {
          ...(bar && inv !== undefined ? { invertIfNegative: inv } : {}),
          ...(pointColor === undefined ? {} : { color: pointColor }),
          ...(pStyle.line === undefined ? {} : { line: pStyle.line }),
          ...(pMarker === undefined ? {} : { marker: pMarker }),
          ...(pExplosion === undefined ? {} : { explosion: pExplosion }),
        };
      }
    }
  }

  const dLblsCursor = serCursor.child(C_NS, "dLbls");
  let dLblsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          kind,
          false,
          inheritedChartStyle,
          ctx,
          groupLabels,
        );

  if (dLblsResult?.dataLabels !== false) {
    const groupSettings = groupLabels?.dataLabels || undefined;
    const category = categoryLabelOverride(
      mergeCategoryFlags(source.categoryRange, dLblsResult?.categoryFlags),
      mergeCategoryFlags(source.categoryRange, groupLabels?.categoryFlags),
      groupSettings?.category,
    );
    if (category !== undefined) {
      dLblsResult = {
        ...dLblsResult,
        pointLabels: dLblsResult?.pointLabels ?? new Map(),
        dataLabels: { ...dLblsResult?.dataLabels, category },
      };
    }
  }

  const catData = source.categories;

  const valCursor = serCursor.child(C_NS, "val");
  const valData =
    valCursor === undefined ? [] : readNumericDataSource(valCursor);

  const smoothCursor = serCursor.child(C_NS, "smooth");
  const smoothVal = readBoolVal(smoothCursor);
  const smooth = kind === "line" ? smoothVal : undefined;

  const fitPoints = valData.flatMap((y, valueIndex) =>
    y === null || !Number.isFinite(y) ? [] : [{ x: valueIndex + 1, y }],
  );
  const trendlines = readSeriesTrendlines(
    serCursor,
    kind,
    stacking,
    valData.length,
    fitPoints,
    chartStyle,
    ctx,
  );
  const errorBars = readCategoryErrorBars(serCursor, kind, valData.length, ctx);

  const datalabelsRange = source.range?.values;
  const categories =
    catData.values.length === 0 && valData.length > 0
      ? Array.from({ length: valData.length }, (_, i) => String(i + 1))
      : catData.values;
  // A doughnut ring has one editable category per point. A custom cell supplies
  // that category only where its range is on and the ordinary name is off.
  let ringCategories = source.categoryRange ? datalabelsRange : undefined;
  if (
    kind === "doughnut" &&
    !source.categoryRange &&
    datalabelsRange !== undefined
  ) {
    const group =
      groupLabels?.dataLabels !== false && dLblsResult?.dataLabels !== false
        ? groupLabels
        : undefined;
    const base = { ...group?.categoryFlags, ...dLblsResult?.categoryFlags };
    ringCategories = categories.map((category, index) => {
      const groupPoint = group?.pointLabels.get(index);
      const seriesPoint = dLblsResult?.pointLabels.get(index);
      const flags = {
        ...base,
        ...groupPoint?.categoryFlags,
        ...seriesPoint?.categoryFlags,
      };
      return flags.range &&
        !flags.name &&
        (seriesPoint?.settings ?? groupPoint?.settings) !== false
        ? (datalabelsRange[index] ?? category)
        : category;
    });
  }
  const pointCount = Math.max(categories.length, valData.length);
  const total =
    kind === "pie" || kind === "doughnut"
      ? valData.reduce<number>((sum, value) => sum + Math.max(0, value ?? 0), 0)
      : 0;
  for (const [index, dataLabels] of readEffectivePointLabels(
    kind,
    groupLabels,
    dLblsResult,
    pointCount,
    inheritedChartStyle,
    serCursor.xpath,
    (index) => ({
      seriesName: name,
      category: categories[index],
      value: valData[index],
      percent: total > 0 ? (valData[index] ?? 0) / total : undefined,
      cellRange: datalabelsRange?.[index],
    }),
    ctx,
    source.categoryRange,
  )) {
    pointsRecord[index] = { ...pointsRecord[index], dataLabels };
  }
  const normalizedPoints: Record<number, ChartPoint> = {};
  for (const [key, pt] of Object.entries(pointsRecord)) {
    const numKey = Number(key);
    if (numKey >= 0 && Number.isSafeInteger(numKey)) {
      normalizedPoints[numKey] = pt;
    }
  }

  const seriesDataLabels = dLblsResult?.dataLabels;
  return {
    order,
    name,
    categories,
    ...(catData.formula === undefined
      ? {}
      : { categoryFormula: catData.formula }),
    values: valData,
    ...(bar && invertIfNegative !== undefined ? { invertIfNegative } : {}),
    ...(color === undefined ? {} : { color }),
    ...(line === undefined ? {} : { line }),
    ...(explosion === undefined ? {} : { explosion }),
    ...(marker === undefined ? {} : { marker }),
    ...(smooth === undefined ? {} : { smooth }),
    ...(seriesDataLabels === undefined ? {} : { dataLabels: seriesDataLabels }),
    ...(Object.keys(normalizedPoints).length === 0
      ? {}
      : { points: normalizedPoints }),
    ...(trendlines === undefined || pointCount === 0 ? {} : { trendlines }),
    ...(errorBars === undefined ? {} : { errorBars }),
    ...(ringCategories === undefined || ringCategories.length === 0
      ? {}
      : { datalabelsRange: ringCategories }),
  };
}

function readScatterSeries(
  serCursor: XmlElementCursor,
  groupLine: ScatterLine | undefined,
  groupMarkers: boolean,
  fallbackIndex: number,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  chartStyle: NativeChartTextStyle | undefined,
  groupLabels: ImportedDataLabelsResult | undefined,
  ctx: ChartImportContext,
): {
  readonly order: number;
  readonly series: ScatterChartSeries;
} {
  const idx = readIntVal(serCursor.child(C_NS, "idx")) ?? fallbackIndex;
  const order = readIntVal(serCursor.child(C_NS, "order")) ?? idx;
  const nativeName = readSeriesName(serCursor.child(C_NS, "tx"));
  const name = nativeName?.trim() ? nativeName : `Series ${fallbackIndex + 1}`;

  const spPr = readChartSpPr(serCursor, ctx);
  const showLine = groupLine !== undefined && groupLine !== false;
  const spStyle = spPr === undefined ? {} : readSeriesSpPr(spPr, !showLine);

  const markerCursor = serCursor.child(C_NS, "marker");
  const rawMarker =
    markerCursor === undefined
      ? undefined
      : readMarkerElement(markerCursor, ctx);
  const marker =
    !groupMarkers
      ? undefined
      : rawMarker;

  const pointsRecord: Record<number, ScatterChartPoint> = {};
  for (const dPt of serCursor.children(C_NS, "dPt")) {
    const pointIdx = readIntVal(dPt.child(C_NS, "idx"));
    const pMarkerCursor = dPt.child(C_NS, "marker");
    const rawPMarker =
      pMarkerCursor === undefined
        ? undefined
        : readMarkerElement(pMarkerCursor, ctx);
    const pMarker =
      !groupMarkers
        ? undefined
        : rawPMarker;
    const pSpPr = readChartSpPr(dPt, ctx);
    const pStyle = pSpPr === undefined ? {} : readSeriesSpPr(pSpPr, false);
    consumeSubtree(dPt);
    if (pointIdx !== undefined && pointIdx >= 0) {
      if (
        pStyle.color !== undefined ||
        pStyle.line !== undefined ||
        pMarker !== undefined
      ) {
        pointsRecord[pointIdx] = {
          ...(pStyle.color === undefined ? {} : { color: pStyle.color }),
          ...(pStyle.line === undefined ? {} : { line: pStyle.line }),
          ...(pMarker === undefined ? {} : { marker: pMarker }),
        };
      }
    }
  }

  const dLblsCursor = serCursor.child(C_NS, "dLbls");
  const dLblsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          "scatter",
          false,
          inheritedChartStyle,
          ctx,
          groupLabels,
        );

  const xCursor = serCursor.child(C_NS, "xVal");
  const yCursor = serCursor.child(C_NS, "yVal");
  let x = xCursor === undefined ? [] : readNumericDataSource(xCursor);
  let y = yCursor === undefined ? [] : readNumericDataSource(yCursor);
  if (x.length !== y.length) {
    const maxLen = Math.max(x.length, y.length);
    if (x.length < maxLen) {
      x = [...x, ...Array.from<null>({ length: maxLen - x.length }).fill(null)];
    }
    if (y.length < maxLen) {
      y = [...y, ...Array.from<null>({ length: maxLen - y.length }).fill(null)];
    }
  }

  const fitPoints = x.flatMap((xv, pointIdx) => {
    const yv = y[pointIdx];
    return xv === null ||
      yv === undefined ||
      yv === null ||
      !Number.isFinite(xv) ||
      !Number.isFinite(yv)
      ? []
      : [{ x: xv, y: yv }];
  });
  const trendlines = readSeriesTrendlines(
    serCursor,
    "scatter",
    undefined,
    x.length,
    fitPoints,
    chartStyle,
    ctx,
  );
  const errorBars = readScatterErrorBars(serCursor, x.length, ctx);

  const smoothCursor = serCursor.child(C_NS, "smooth");
  if (smoothCursor !== undefined) consumeSubtree(smoothCursor);

  const datalabelsRange = readSeriesDataLabelRange(serCursor, ctx);
  for (const [index, dataLabels] of readEffectivePointLabels(
    "scatter",
    groupLabels,
    dLblsResult,
    x.length,
    inheritedChartStyle,
    serCursor.xpath,
    (index) => ({
      seriesName: name,
      xValue: x[index],
      value: y[index],
      cellRange: datalabelsRange?.values[index],
    }),
    ctx,
  )) {
    pointsRecord[index] = {
      ...pointsRecord[index],
      dataLabels: dataLabels as false | ScatterDataLabels,
    };
  }
  const normalizedPoints: Record<number, ScatterChartPoint> = {};
  for (const [key, pt] of Object.entries(pointsRecord)) {
    const numKey = Number(key);
    if (numKey >= 0 && Number.isSafeInteger(numKey)) {
      normalizedPoints[numKey] = pt;
    }
  }

  const seriesDataLabels = dLblsResult?.dataLabels;
  return {
    order,
    series: {
      name,
      x,
      y,
      ...(spStyle.color === undefined ? {} : { color: spStyle.color }),
      ...(spStyle.line === undefined ? {} : { line: spStyle.line }),
      ...(seriesDataLabels === undefined
        ? {}
        : { dataLabels: seriesDataLabels as false | ScatterDataLabels }),
      ...(marker === undefined ? {} : { marker }),
      ...(Object.keys(normalizedPoints).length === 0
        ? {}
        : { points: normalizedPoints }),
      ...(trendlines === undefined ? {} : { trendlines }),
      ...(errorBars === undefined ? {} : { errorBars }),
    },
  };
}

type ImportedAxisRecord = {
  readonly id: number;
  readonly kind: "category" | "value";
  readonly crossAxisId?: number;
  readonly position?: ChartAxisPosition;
  readonly visible?: boolean;
  readonly reversed?: boolean;
  readonly gridlines?: boolean | ChartLine;
  readonly minorGridlines?: boolean | ChartLine;
  readonly line?: boolean | ChartLine;
  readonly style?: ChartTextStyle;
  readonly title?: ChartTitle;
  readonly majorTickMark?: ChartTickMark;
  readonly minorTickMark?: ChartTickMark;
  readonly tickLabelPosition?: ChartTickLabelPosition;
  readonly min?: number;
  readonly max?: number;
  readonly majorUnit?: number;
  readonly minorUnit?: number;
  readonly numberFormat?: string;
  readonly logBase?: number;
  readonly rawCrossing?:
    | { readonly kind: "crosses"; readonly value: ChartAxisCrossing }
    | { readonly kind: "crossesAt"; readonly value: number };
};

function readAxisGridline(
  el: XmlElementCursor | undefined,
  ctx: ChartImportContext,
): boolean | ChartLine | undefined {
  if (el === undefined) return undefined;
  const spPr = readChartSpPr(el, ctx);
  const result =
    spPr === undefined ? true : (readLineFromSpPr(spPr).line ?? true);
  consumeSubtree(el);
  return result;
}

function readAxisElement(
  axisCursor: XmlElementCursor,
  kind: "category" | "value",
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
): ImportedAxisRecord | undefined {
  const id = readIntVal(axisCursor.child(C_NS, "axId"));
  if (id === undefined) return undefined;

  let reversed: boolean | undefined;
  let min: number | undefined;
  let max: number | undefined;
  let logBase: number | undefined;
  const scaling = axisCursor.child(C_NS, "scaling");
  if (scaling !== undefined) {
    const orientation = readValAttr(scaling.child(C_NS, "orientation"));
    if (orientation === "maxMin") reversed = true;
    if (kind === "value") {
      logBase = readFloatVal(scaling.child(C_NS, "logBase"));
      min = readFloatVal(scaling.child(C_NS, "min"));
      max = readFloatVal(scaling.child(C_NS, "max"));
    }
    consumeSubtree(scaling);
  }

  const deleted = readBoolVal(axisCursor.child(C_NS, "delete"));
  const visible = deleted === true ? false : undefined;

  let position: ChartAxisPosition | undefined;
  const axPos = axisCursor.child(C_NS, "axPos");
  if (axPos !== undefined) {
    const val = axPos.attrsObject(["val"])["val"];
    if (val !== undefined) {
      position = chartAxisPositionFromNative[val];
    }
  }

  const gridlines = readAxisGridline(
    axisCursor.child(C_NS, "majorGridlines"),
    ctx,
  );
  const minorGridlines = readAxisGridline(
    axisCursor.child(C_NS, "minorGridlines"),
    ctx,
  );

  const txPr = axisCursor.child(C_NS, "txPr");
  const rawAxisStyle =
    txPr === undefined ? undefined : readChartTextProperties(txPr, ctx);
  const style = diffNativeChartStyle(rawAxisStyle, inheritedChartStyle);

  const titleCursor = axisCursor.child(C_NS, "title");
  const title =
    titleCursor === undefined
      ? undefined
      : readChartTitle(
          titleCursor,
          cascadeChartStyle(inheritedChartStyle, rawAxisStyle),
          ctx,
        );

  const numFmtCursor = axisCursor.child(C_NS, "numFmt");
  let numberFormat: string | undefined;
  if (numFmtCursor !== undefined) {
    const code = numFmtCursor.attr("formatCode");
    const sourceLinked = numFmtCursor.attr("sourceLinked");
    if (
      kind === "value" &&
      code !== undefined &&
      code.trim() !== "" &&
      (sourceLinked === "0" || sourceLinked === "false" || code !== "General")
    ) {
      numberFormat = code;
    }
    consumeSubtree(numFmtCursor);
  }

  const majorTickParsed = TickMarkSchema.safeParse(
    axisCursor.child(C_NS, "majorTickMark")?.attrsObject(["val"]) ?? {},
  );
  const majorTickMark = majorTickParsed.success
    ? majorTickParsed.data.val
    : undefined;

  const minorTickParsed = TickMarkSchema.safeParse(
    axisCursor.child(C_NS, "minorTickMark")?.attrsObject(["val"]) ?? {},
  );
  const minorTickMark = minorTickParsed.success
    ? minorTickParsed.data.val
    : undefined;

  const tickLblParsed = TickLblPosSchema.safeParse(
    axisCursor.child(C_NS, "tickLblPos")?.attrsObject(["val"]) ?? {},
  );
  const tickLabelPosition = tickLblParsed.success
    ? tickLblParsed.data.val
    : undefined;

  let line: boolean | ChartLine | undefined;
  const spPr = readChartSpPr(axisCursor, ctx);
  if (spPr !== undefined) {
    const lineRes = readLineFromSpPr(spPr);
    if (lineRes.noLine) line = false;
    else if (lineRes.line !== undefined) line = lineRes.line;
    consumeSubtree(spPr);
  }

  const crossAxisId = readIntVal(axisCursor.child(C_NS, "crossAx"));

  let rawCrossing: ImportedAxisRecord["rawCrossing"];
  const crossesAtCursor = axisCursor.child(C_NS, "crossesAt");
  const crossesCursor = axisCursor.child(C_NS, "crosses");
  if (crossesAtCursor !== undefined) {
    const val = readFloatVal(crossesAtCursor);
    if (val !== undefined) rawCrossing = { kind: "crossesAt", value: val };
  } else if (crossesCursor !== undefined) {
    const parsedCross = CrossesSchema.safeParse(
      crossesCursor.attrsObject(["val"]),
    );
    if (parsedCross.success) {
      rawCrossing = { kind: "crosses", value: parsedCross.data.val };
    }
  }

  const majorUnit =
    kind === "value"
      ? readFloatVal(axisCursor.child(C_NS, "majorUnit"))
      : undefined;
  const minorUnit =
    kind === "value"
      ? readFloatVal(axisCursor.child(C_NS, "minorUnit"))
      : undefined;

  for (const tag of [
    "crossBetween",
    "auto",
    "lblAlgn",
    "lblOffset",
    "noMultiLvlLbl",
    "tickLblSkip",
    "tickMarkSkip",
  ]) {
    const el = axisCursor.child(C_NS, tag);
    if (el !== undefined) consumeSubtree(el);
  }

  return {
    id,
    kind,
    ...(crossAxisId === undefined ? {} : { crossAxisId }),
    ...(position === undefined ? {} : { position }),
    ...(visible === undefined ? {} : { visible }),
    ...(reversed === undefined ? {} : { reversed }),
    ...(gridlines === undefined ? {} : { gridlines }),
    ...(minorGridlines === undefined ? {} : { minorGridlines }),
    ...(line === undefined ? {} : { line }),
    ...(style === undefined ? {} : { style }),
    ...(title === undefined ? {} : { title }),
    ...(majorTickMark === undefined ? {} : { majorTickMark }),
    ...(minorTickMark === undefined ? {} : { minorTickMark }),
    ...(tickLabelPosition === undefined ? {} : { tickLabelPosition }),
    ...(min === undefined ? {} : { min }),
    ...(max === undefined ? {} : { max }),
    ...(majorUnit !== undefined && majorUnit > 0 ? { majorUnit } : {}),
    ...(minorUnit !== undefined && minorUnit > 0 ? { minorUnit } : {}),
    ...(numberFormat === undefined ? {} : { numberFormat }),
    ...(logBase !== undefined && logBase >= 2 && logBase <= 1000
      ? { logBase }
      : {}),
    ...(rawCrossing === undefined ? {} : { rawCrossing }),
  };
}

type ImportedGroupDraft =
  | {
      readonly kind: Exclude<ChartKind, "scatter">;
      readonly varyColors?: boolean | undefined;
      readonly xpath: string;
      readonly axisIds: readonly (number | undefined)[];
      readonly series: readonly ImportedCategorySeriesDraft[];
      readonly dataLabels?: false | ChartDataLabelSettings;
      readonly stacking?: "stacked" | "percent";
      readonly gapWidth?: number;
      readonly overlap?: number;
      readonly explosion?: number;
      readonly firstSliceAngle?: number;
      readonly holeSize?: number;
    }
  | {
      readonly kind: "scatter";
      readonly varyColors?: boolean | undefined;
      readonly xpath: string;
      readonly axisIds: readonly (number | undefined)[];
      readonly series: readonly ScatterChartSeries[];
      readonly dataLabels?: false | ScatterDataLabels;
      readonly line?: ScatterLine;
      readonly markers: boolean;
    };

function reportInvalidGroupPointLabelIndexes(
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

function readChartGroupElement(
  groupCursor: XmlElementCursor,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
): ImportedGroupDraft | undefined {
  const local = groupCursor.localName;
  const varyColors = readBoolVal(groupCursor.child(C_NS, "varyColors"), true);

  if (local === "scatterChart") {
    const styleCursor = groupCursor.child(C_NS, "scatterStyle");
    const parsedStyle = ScatterStyleSchema.safeParse(
      styleCursor?.attrsObject(["val"]) ?? {},
    );
    const styleVal = parsedStyle.success ? parsedStyle.data.val : "lineMarker";
    let line: ScatterLine | undefined;
    let markers = true;
    if (styleVal === "marker") {
      line = false;
      markers = true;
    } else if (styleVal === "line") {
      line = "straight";
      markers = false;
    } else if (styleVal === "lineMarker") {
      line = "straight";
      markers = true;
    } else if (styleVal === "smooth") {
      line = "smooth";
      markers = false;
    } else if (styleVal === "smoothMarker") {
      line = "smooth";
      markers = true;
    }

    const dLblsCursor = groupCursor.child(C_NS, "dLbls");
    const groupLabelsResult =
      dLblsCursor === undefined
        ? undefined
        : readDataLabelsElement(
            dLblsCursor,
            "scatter",
            true,
            inheritedChartStyle,
            ctx,
          );
    const groupLabels = groupLabelsResult?.dataLabels;
    const seriesBaseStyle = cascadeChartStyle(
      inheritedChartStyle,
      groupLabelsResult?.style,
    );

    const rawEntries = groupCursor
      .children(C_NS, "ser")
      .map((ser, idx) =>
        readScatterSeries(
          ser,
          line,
          markers,
          idx,
          seriesBaseStyle,
          inheritedChartStyle,
          groupLabelsResult,
          ctx,
        ),
      )
      .toSorted((a, b) => a.order - b.order);
    const rawSeries = rawEntries.map((entry) => entry.series);
    reportInvalidGroupPointLabelIndexes(
      dLblsCursor,
      rawSeries.reduce((max, series) => Math.max(max, series.x.length), 0),
      ctx.location,
      ctx.diagnostics,
    );

    const axisIds = groupCursor
      .children(C_NS, "axId")
      .map((c) => readIntVal(c));

    return {
      kind: "scatter",
      xpath: groupCursor.xpath,
      varyColors,
      axisIds,
      series: rawSeries,
      markers,
      ...(line === undefined ? {} : { line }),
      ...(groupLabels === undefined
        ? {}
        : { dataLabels: groupLabels as false | ScatterDataLabels }),
    };
  }

  let kind: Exclude<ChartKind, "scatter">;
  if (local === "barChart") {
    const barDirCursor = groupCursor.child(C_NS, "barDir");
    const parsedDir = BarDirSchema.safeParse(
      barDirCursor?.attrsObject(["val"]) ?? {},
    );
    kind = parsedDir.success && parsedDir.data.val === "bar" ? "bar" : "column";
  } else if (local === "lineChart") {
    kind = "line";
  } else if (local === "areaChart") {
    kind = "area";
  } else if (local === "pieChart") {
    kind = "pie";
  } else if (local === "doughnutChart") {
    kind = "doughnut";
  } else {
    return undefined;
  }

  let stacking: "stacked" | "percent" | undefined;
  if (
    kind === "column" ||
    kind === "bar" ||
    kind === "line" ||
    kind === "area"
  ) {
    const groupingCursor = groupCursor.child(C_NS, "grouping");
    const parsedGrouping = GroupingSchema.safeParse(
      groupingCursor?.attrsObject(["val"]) ?? {},
    );
    if (parsedGrouping.success) {
      if (parsedGrouping.data.val === "stacked") stacking = "stacked";
      else if (parsedGrouping.data.val === "percentStacked")
        stacking = "percent";
    }
  }

  const seriesSources = groupCursor
    .children(C_NS, "ser")
    .map((ser) => ({ ser, source: readSeriesCategoryData(ser, ctx) }));
  const dLblsCursor = groupCursor.child(C_NS, "dLbls");
  const groupLabelsResult =
    dLblsCursor === undefined
      ? undefined
      : readDataLabelsElement(
          dLblsCursor,
          kind,
          true,
          inheritedChartStyle,
          ctx,
          undefined,
          seriesSources.every(({ source }) => source.categoryRange),
        );
  const groupLabels = groupLabelsResult?.dataLabels;
  const seriesBaseStyle = cascadeChartStyle(
    inheritedChartStyle,
    groupLabelsResult?.style,
  );

  const rawSeries = seriesSources
    .map(({ ser, source }, idx) =>
      readCategorySeries(
        ser,
        kind,
        idx,
        source,
        stacking,
        seriesBaseStyle,
        inheritedChartStyle,
        groupLabelsResult,
        ctx,
      ),
    )
    .toSorted((a, b) => a.order - b.order);
  reportInvalidGroupPointLabelIndexes(
    dLblsCursor,
    rawSeries.reduce(
      (max, series) =>
        Math.max(max, series.categories.length, series.values.length),
      0,
    ),
    ctx.location,
    ctx.diagnostics,
  );

  let gapWidth: number | undefined;
  let overlap: number | undefined;
  if (kind === "column" || kind === "bar") {
    const gw = readIntVal(groupCursor.child(C_NS, "gapWidth"));
    if (gw !== undefined && gw >= 0 && gw <= 500) gapWidth = gw;
    const ov = readIntVal(groupCursor.child(C_NS, "overlap"));
    if (ov !== undefined && ov >= -100 && ov <= 100) overlap = ov;
  }

  if (kind === "line") {
    const markerEl = groupCursor.child(C_NS, "marker");
    if (markerEl !== undefined) consumeSubtree(markerEl);
    const smoothEl = groupCursor.child(C_NS, "smooth");
    if (smoothEl !== undefined) consumeSubtree(smoothEl);
  }

  let firstSliceAngle: number | undefined;
  let holeSize: number | undefined;
  if (kind === "pie" || kind === "doughnut") {
    const ang = readIntVal(groupCursor.child(C_NS, "firstSliceAng"));
    if (ang !== undefined && ang >= 0 && ang <= 360) firstSliceAngle = ang;
    if (kind === "doughnut") {
      const hs = readIntVal(groupCursor.child(C_NS, "holeSize"));
      if (hs !== undefined && hs >= 10 && hs <= 90) holeSize = hs;
    }
  }

  const axisIds = groupCursor.children(C_NS, "axId").map((c) => readIntVal(c));

  return {
    kind,
    xpath: groupCursor.xpath,
    varyColors,
    axisIds,
    series: rawSeries,
    ...(groupLabels === undefined ? {} : { dataLabels: groupLabels }),
    ...(stacking === undefined ? {} : { stacking }),
    ...(gapWidth === undefined ? {} : { gapWidth }),
    ...(overlap === undefined ? {} : { overlap }),
    ...(firstSliceAngle === undefined ? {} : { firstSliceAngle }),
    ...(holeSize === undefined ? {} : { holeSize }),
  };
}

function narrowGroupDataLabels<const P extends ChartDataLabelPosition>(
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

function sameStringArray(a: readonly string[], b: readonly string[]): boolean {
  return a.length === b.length && a.every((item, idx) => item === b[idx]);
}

type RawAxisCrossing =
  | { readonly kind: "crosses"; readonly value: ChartAxisCrossing }
  | { readonly kind: "crossesAt"; readonly value: number };

function sameRawCrossing(
  left: RawAxisCrossing,
  right: RawAxisCrossing,
): boolean {
  return left.kind === right.kind && left.value === right.value;
}

function positionForImportedRawCrossing(
  crossing: RawAxisCrossing,
  partner: ImportedAxisRecord,
  direction: "horizontal" | "vertical",
): ChartAxisPosition | undefined {
  if (crossing.kind !== "crosses" || crossing.value === "autoZero") {
    return undefined;
  }
  const maxAtFarEnd = partner.reversed !== true;
  if (direction === "vertical") {
    return (crossing.value === "max") === maxAtFarEnd ? "right" : "left";
  }
  return (crossing.value === "max") === maxAtFarEnd ? "top" : "bottom";
}

function importedCrossesKnownValueInterior(
  crossing: RawAxisCrossing,
  partner: ImportedAxisRecord,
): boolean {
  if (partner.kind !== "value") return false;
  if (partner.min === undefined || partner.max === undefined) return false;
  const low = Math.min(partner.min, partner.max);
  const high = Math.max(partner.min, partner.max);
  if (crossing.kind === "crossesAt") {
    return crossing.value > low && crossing.value < high;
  }
  return (
    crossing.kind === "crosses" &&
    crossing.value === "autoZero" &&
    low < 0 &&
    high > 0
  );
}

function importedKnownValueEndpoint(
  crossing: RawAxisCrossing,
  partner: ImportedAxisRecord,
): "min" | "max" | undefined {
  if (partner.kind !== "value") return undefined;
  if (
    partner.min === undefined ||
    partner.max === undefined ||
    partner.min === partner.max
  ) {
    return undefined;
  }
  if (crossing.kind === "crossesAt") {
    if (crossing.value === partner.min) return "min";
    if (crossing.value === partner.max) return "max";
    return undefined;
  }
  if (crossing.kind !== "crosses" || crossing.value !== "autoZero") {
    return undefined;
  }
  if (partner.min === 0) return "min";
  if (partner.max === 0) return "max";
  return undefined;
}

function trimSeriesPointsToLength<T>(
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

/** Resolves leader-line visibility once the final point indexes are known. */
function normalizeCircularLeaderLines<T extends Pick<ImportedCategorySeriesDraft, "dataLabels" | "points">>(
  kind: "pie" | "doughnut",
  series: readonly T[],
  groupLabels: false | ChartDataLabelSettings | undefined,
) {
  if (
    (!groupLabels || groupLabels.leaderLines === undefined) &&
    !series.some(
      ({ dataLabels }) => dataLabels && dataLabels.leaderLines !== undefined,
    )
  ) {
    return { series, dataLabels: groupLabels };
  }
  const withVisibility = series.map((item) => {
    const labels = mergeDataLabels(groupLabels, item.dataLabels);
    const visible = hasVisibleSeriesDataLabels(kind, labels, item.points);
    return { item, visible };
  });
  const dataLabels = withVisibility.some(({ visible }) => visible)
    ? groupLabels
    : omitLeaderLines(groupLabels);
  const enabledGroupLines = dataLabels && dataLabels.leaderLines;
  return {
    dataLabels,
    series: withVisibility.map(({ item, visible }) => {
      const labels = item.dataLabels;
      if (visible || labels === false) return item;
      const normalized = enabledGroupLines
        ? { ...labels, leaderLines: false }
        : omitLeaderLines(labels);
      if (normalized === labels) return item;
      const { dataLabels: _labels, ...rest } = item;
      return normalized === undefined
        ? rest
        : { ...rest, dataLabels: normalized };
    }),
  };
}

function omitLeaderLines(
  labels: false | ChartDataLabelSettings | undefined,
): false | ChartDataLabelSettings | undefined {
  if (!labels || labels.leaderLines === undefined) return labels;
  const { leaderLines: _leaderLines, ...remaining } = labels;
  return Object.keys(remaining).length === 0 ? undefined : remaining;
}

function alignCustomErrorBars(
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

function filterValidTrendlines(
  trendlines: readonly ChartTrendline[] | undefined,
  pointCount: number,
): readonly ChartTrendline[] | undefined {
  if (trendlines === undefined) return undefined;
  const kept = trendlines.filter(
    (item) => item.type !== "movingAverage" || item.period < pointCount,
  );
  return kept.length === 0 ? undefined : kept;
}

function buildChartAxesAndGroups(
  groupDrafts: readonly ImportedGroupDraft[],
  importedAxes: readonly ImportedAxisRecord[],
  unsupportedAxisIds: ReadonlySet<number>,
  chartLocation: ImportLocation,
  diagnostics: ImportDiagnostic[],
): { readonly axes?: ChartAxes; readonly groups: readonly ChartGroup[] } {
  const axisById = new Map(importedAxes.map((ax) => [ax.id, ax]));
  const axisDirectionById = new Map<number, "horizontal" | "vertical">();
  const referencedAxisIds = new Set<number>();
  const validGroupDrafts: ImportedGroupDraft[] = [];

  for (const group of groupDrafts) {
    const needsAxes = group.kind !== "pie" && group.kind !== "doughnut";
    const [firstId, secondId] = group.axisIds;
    const firstAxis = firstId === undefined ? undefined : axisById.get(firstId);
    const secondAxis =
      secondId === undefined ? undefined : axisById.get(secondId);
    const firstUnsupported =
      firstAxis === undefined &&
      firstId !== undefined &&
      unsupportedAxisIds.has(firstId);
    const secondUnsupported =
      secondAxis === undefined &&
      secondId !== undefined &&
      unsupportedAxisIds.has(secondId);
    const firstKind = group.kind === "scatter" ? "value" : "category";
    const firstDir = group.kind === "bar" ? "vertical" : "horizontal";
    const secondDir = group.kind === "bar" ? "horizontal" : "vertical";
    const brokenAxes =
      group.axisIds.length !== 2 ||
      firstId === secondId ||
      (firstAxis === undefined
        ? !firstUnsupported
        : firstAxis.kind !== firstKind) ||
      (secondAxis === undefined
        ? !secondUnsupported
        : secondAxis.kind !== "value");
    if (group.series.length === 0 || (needsAxes && brokenAxes)) {
      diagnostics.push({
        code: "corrupt-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...chartLocation, xpath: group.xpath },
      });
      continue;
    }
    if (!needsAxes) {
      validGroupDrafts.push(group);
      continue;
    }
    // Verify both references before cascading omission. An unsupported axis
    // must not hide a dangling reference on the same group.
    if (firstAxis === undefined || secondAxis === undefined) continue;

    const firstExistingDir = axisDirectionById.get(firstAxis.id);
    const secondExistingDir = axisDirectionById.get(secondAxis.id);
    const nextAxisCount =
      referencedAxisIds.size +
      Number(!referencedAxisIds.has(firstAxis.id)) +
      Number(!referencedAxisIds.has(secondAxis.id));
    if (
      (firstExistingDir !== undefined && firstExistingDir !== firstDir) ||
      (secondExistingDir !== undefined && secondExistingDir !== secondDir) ||
      nextAxisCount > 4
    ) {
      diagnostics.push({
        code: "corrupt-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...chartLocation, xpath: group.xpath },
      });
      continue;
    }
    axisDirectionById.set(firstAxis.id, firstDir);
    axisDirectionById.set(secondAxis.id, secondDir);
    referencedAxisIds.add(firstAxis.id);
    referencedAxisIds.add(secondAxis.id);
    validGroupDrafts.push(group);
  }

  if (validGroupDrafts.length === 0) {
    return { groups: [] };
  }

  // Map native crosses/crossesAt back to author-facing crossing partners.
  // An OOXML crossing on axis A positions A in crossAx partner B's domain.
  const incomingByTarget = new Map<number, ImportedAxisRecord[]>();
  for (const ax of importedAxes) {
    if (ax.crossAxisId === undefined) continue;
    const list = incomingByTarget.get(ax.crossAxisId) ?? [];
    list.push(ax);
    incomingByTarget.set(ax.crossAxisId, list);
  }

  const partnerCrossingFor = new Map<number, RawAxisCrossing>();
  const omitPositionIds = new Set<number>();
  for (const [targetId, incoming] of incomingByTarget.entries()) {
    const targetAxis = axisById.get(targetId);
    if (targetAxis === undefined || incoming.length === 0) continue;
    const firstCrossing = incoming[0]?.rawCrossing;
    if (firstCrossing === undefined) continue;
    if (
      !incoming.every(
        (ax) =>
          ax.rawCrossing !== undefined &&
          sameRawCrossing(ax.rawCrossing, firstCrossing),
      )
    ) {
      continue;
    }

    if (firstCrossing.kind === "crossesAt") {
      if (
        targetAxis.kind === "category" &&
        (!Number.isSafeInteger(firstCrossing.value) || firstCrossing.value < 1)
      ) {
        continue;
      }
      partnerCrossingFor.set(targetId, firstCrossing);
      for (const ax of incoming) {
        if (ax.position === undefined) continue;
        const axDir = axisDirectionById.get(ax.id);
        const endpoint = importedKnownValueEndpoint(firstCrossing, targetAxis);
        const endpointEdge =
          endpoint !== undefined && axDir !== undefined
            ? positionForImportedRawCrossing(
                { kind: "crosses", value: endpoint },
                targetAxis,
                axDir,
              )
            : undefined;
        if (
          importedCrossesKnownValueInterior(firstCrossing, targetAxis) ||
          (endpointEdge !== undefined && endpointEdge !== ax.position)
        ) {
          omitPositionIds.add(ax.id);
        }
      }
      continue;
    }

    if (firstCrossing.value === "autoZero") {
      if (importedCrossesKnownValueInterior(firstCrossing, targetAxis)) {
        partnerCrossingFor.set(targetId, firstCrossing);
        for (const ax of incoming) {
          omitPositionIds.add(ax.id);
        }
      }
      continue;
    }

    const agreesWithPositions = incoming.every((ax) => {
      if (ax.position === undefined) return true;
      const axDir = axisDirectionById.get(ax.id);
      if (axDir === undefined) return true;
      const edge = positionForImportedRawCrossing(
        firstCrossing,
        targetAxis,
        axDir,
      );
      return edge === undefined || edge === ax.position;
    });
    if (agreesWithPositions) {
      partnerCrossingFor.set(targetId, firstCrossing);
    }
  }

  // Assign deterministic semantic names for axes.
  const axisNameById = new Map<number, string>();
  const usedNames = new Set<string>();
  const assignName = (id: number, preferred: string): string => {
    const existing = axisNameById.get(id);
    if (existing !== undefined) return existing;
    let candidate = preferred;
    let suffix = 2;
    while (usedNames.has(candidate)) {
      candidate = `${preferred}${suffix}`;
      suffix += 1;
    }
    usedNames.add(candidate);
    axisNameById.set(id, candidate);
    return candidate;
  };

  for (const group of validGroupDrafts) {
    if (group.kind === "pie" || group.kind === "doughnut") continue;
    if (group.kind === "scatter") {
      const [xId, yId] = group.axisIds;
      if (xId !== undefined) assignName(xId, "x");
      if (yId !== undefined) assignName(yId, "y");
    } else {
      const [catId, valId] = group.axisIds;
      if (catId !== undefined) assignName(catId, "category");
      if (valId !== undefined) assignName(valId, "value");
    }
  }

  const axesRecord: Record<string, ChartAxis> = {};
  for (const ax of importedAxes) {
    const name = axisNameById.get(ax.id);
    if (name === undefined) continue; // unreferenced axis
    const partnerCrossing = partnerCrossingFor.get(ax.id);
    const keepPosition =
      ax.position !== undefined && !omitPositionIds.has(ax.id);
    const common = {
      ...(ax.visible === undefined ? {} : { visible: ax.visible }),
      ...(ax.gridlines === undefined ? {} : { gridlines: ax.gridlines }),
      ...(ax.minorGridlines === undefined
        ? {}
        : { minorGridlines: ax.minorGridlines }),
      ...(ax.line === undefined ? {} : { line: ax.line }),
      ...(ax.style === undefined ? {} : { style: ax.style }),
      ...(ax.title === undefined ? {} : { title: ax.title }),
      ...(ax.majorTickMark === undefined
        ? {}
        : { majorTickMark: ax.majorTickMark }),
      ...(ax.minorTickMark === undefined
        ? {}
        : { minorTickMark: ax.minorTickMark }),
      ...(ax.tickLabelPosition === undefined
        ? {}
        : { tickLabelPosition: ax.tickLabelPosition }),
      ...(ax.reversed === undefined ? {} : { reversed: ax.reversed }),
      ...(keepPosition ? { position: ax.position } : {}),
      ...(partnerCrossing?.kind === "crosses"
        ? { crosses: partnerCrossing.value }
        : partnerCrossing?.kind === "crossesAt" &&
      (ax.kind !== "category" ||
        (Number.isSafeInteger(partnerCrossing.value) &&
          partnerCrossing.value >= 1))
        ? { crossesAt: partnerCrossing.value }
        : {}),
    };
    if (ax.kind === "category") {
      axesRecord[name] = { kind: "category", ...common };
    } else {
      axesRecord[name] = {
        kind: "value",
        ...common,
        ...(ax.min === undefined ? {} : { min: ax.min }),
        ...(ax.max === undefined ? {} : { max: ax.max }),
        ...(ax.majorUnit === undefined ? {} : { majorUnit: ax.majorUnit }),
        ...(ax.minorUnit === undefined ? {} : { minorUnit: ax.minorUnit }),
        ...(ax.numberFormat === undefined
          ? {}
          : { numberFormat: ax.numberFormat }),
        ...(ax.logBase === undefined ? {} : { logBase: ax.logBase }),
      };
    }
  }

  // Ensure shared category axis domains agree across groups referencing the same category axis.
  const sharedDomainByCatAxis = new Map<number, readonly string[]>();
  for (const group of validGroupDrafts) {
    if (
      group.kind === "scatter" ||
      group.kind === "pie" ||
      group.kind === "doughnut"
    ) {
      continue;
    }
    const catId = group.axisIds[0];
    if (catId === undefined || sharedDomainByCatAxis.has(catId)) continue;
    const nonEmpty = group.series.find((s) => s.categories.length > 0);
    if (nonEmpty !== undefined) {
      sharedDomainByCatAxis.set(catId, nonEmpty.categories);
    }
  }

  const groupInputs = validGroupDrafts.map((group) => {
    if (group.kind === "scatter") {
      const [xId, yId] = group.axisIds;
      const xName = xId === undefined ? undefined : axisNameById.get(xId);
      const yName = yId === undefined ? undefined : axisNameById.get(yId);
      const scatterShowLine = group.line !== undefined && group.line !== false;
      const scatterMarkers = scatterShowLine ? group.markers : true;
      const sanitizedScatterSeries = group.series
        .map((item) => {
          const trimmedPoints = trimSeriesPointsToLength(
            item.points,
            item.x.length,
            chartLocation,
            diagnostics,
          );
          const trimmedTrendlines = filterValidTrendlines(
            item.trendlines,
            item.x.length,
          );
          const xErr = alignCustomErrorBars(item.errorBars?.x, item.x.length);
          const yErr = alignCustomErrorBars(item.errorBars?.y, item.y.length);
          const errorBars =
            xErr !== undefined || yErr !== undefined
              ? {
                  ...(xErr === undefined ? {} : { x: xErr }),
                  ...(yErr === undefined ? {} : { y: yErr }),
                }
              : undefined;
          return {
            ...item,
            ...(trimmedPoints === undefined
              ? { points: undefined }
              : { points: trimmedPoints }),
            ...(trimmedTrendlines === undefined
              ? { trendlines: undefined }
              : { trendlines: trimmedTrendlines }),
            ...(errorBars === undefined
              ? { errorBars: undefined }
              : { errorBars }),
          };
        })
        .map((item) => {
          const { points: pt, trendlines: tl, errorBars: eb, ...rest } = item;
          return {
            ...rest,
            ...(pt === undefined ? {} : { points: pt }),
            ...(tl === undefined ? {} : { trendlines: tl }),
            ...(eb === undefined ? {} : { errorBars: eb }),
          };
        });
      return {
        ...(group.varyColors === undefined
          ? {}
          : { varyColors: group.varyColors }),
        kind: "scatter",
        data: { kind: "xy" },
        series: sanitizedScatterSeries,
        ...(xName !== undefined && yName !== undefined && xName !== yName
          ? { axes: { x: xName, y: yName } }
          : {}),
        ...(group.line === undefined ? {} : { line: group.line }),
        markers: scatterMarkers,
        ...(group.dataLabels === undefined
          ? {}
          : { dataLabels: group.dataLabels as false | ScatterDataLabels }),
      };
    }

    if (group.kind === "doughnut") {
      const isIndependent =
        group.series.some((s) => s.datalabelsRange !== undefined) ||
        (group.series.length > 1 &&
          group.series.some(
            (s) =>
              (s.categoryFormula !== undefined &&
                group.series[0]?.categoryFormula !== undefined &&
                s.categoryFormula !== group.series[0].categoryFormula) ||
              !sameStringArray(s.categories, group.series[0]?.categories ?? []),
          ));

      if (isIndependent) {
        const series = group.series.map((item) => {
          const cats = item.datalabelsRange ?? item.categories;
          const values = (
            item.values.length === cats.length
              ? item.values
              : cats.map((_, idx) => item.values[idx] ?? null)
          ).map((v) => (v !== null && v < 0 ? null : v));
          const trimmedPoints = trimSeriesPointsToLength(
            item.points,
            cats.length,
            chartLocation,
            diagnostics,
          );
          return {
            name: item.name,
            categories: cats,
            values,
            ...(item.color === undefined ? {} : { color: item.color }),
            ...(item.line === undefined ? {} : { line: item.line }),
            ...(item.explosion === undefined
              ? {}
              : { explosion: item.explosion }),
            ...(item.dataLabels === undefined
              ? {}
              : { dataLabels: item.dataLabels }),
            ...(trimmedPoints === undefined ? {} : { points: trimmedPoints }),
          };
        });
        const normalized = normalizeCircularLeaderLines(
          group.kind,
          series,
          group.dataLabels,
        );
        const indDoughnutLabels = narrowGroupDataLabels(
          normalized.dataLabels,
          [],
        );
        return {
          ...(group.varyColors === undefined
            ? {}
            : { varyColors: group.varyColors }),
          kind: "doughnut",
          data: { kind: "independent-categories" },
          series: normalized.series,
          ...(group.firstSliceAngle === undefined
            ? {}
            : { firstSliceAngle: group.firstSliceAngle }),
          ...(group.holeSize === undefined ? {} : { holeSize: group.holeSize }),
          ...(indDoughnutLabels === undefined
            ? {}
            : {
                dataLabels: indDoughnutLabels as
                  | false
                  | (Omit<ChartDataLabels, "position"> & {
                      readonly position?: never;
                    }),
              }),
        };
      }
    }

    const catAxisId =
      group.kind === "pie" || group.kind === "doughnut"
        ? undefined
        : group.axisIds[0];
    const domain =
      (catAxisId !== undefined
        ? sharedDomainByCatAxis.get(catAxisId)
        : undefined) ??
      group.series.find((s) => s.categories.length > 0)?.categories ??
      [];

    const normalizedSeries = (
      group.kind === "pie" ? group.series.slice(0, 1) : group.series
    ).map((item) => {
      const values =
        domain.length === 0
          ? []
          : item.values.length === domain.length
            ? item.values
            : domain.map((_, idx) => item.values[idx] ?? null);
      const safeValues =
        group.kind === "pie" || group.kind === "doughnut"
          ? values.map((v) => (v !== null && v < 0 ? null : v))
          : values;
      const trimmedPoints = trimSeriesPointsToLength(
        item.points,
        domain.length,
        chartLocation,
        diagnostics,
      );
      const trimmedTrendlines = filterValidTrendlines(
        item.trendlines,
        domain.length,
      );
      const alignedErrorBars = alignCustomErrorBars(
        item.errorBars,
        domain.length,
      );
      return {
        name: item.name,
        values: safeValues,
        ...(item.invertIfNegative === undefined
          ? {}
          : { invertIfNegative: item.invertIfNegative }),
        ...(item.color === undefined ? {} : { color: item.color }),
        ...(item.line === undefined ? {} : { line: item.line }),
        ...(item.explosion === undefined ? {} : { explosion: item.explosion }),
        ...(item.dataLabels === undefined
          ? {}
          : { dataLabels: item.dataLabels }),
        ...(item.marker === undefined ? {} : { marker: item.marker }),
        ...(item.smooth === undefined ? {} : { smooth: item.smooth }),
        ...(trimmedPoints === undefined ? {} : { points: trimmedPoints }),
        ...(trimmedTrendlines === undefined
          ? {}
          : { trendlines: trimmedTrendlines }),
        ...(alignedErrorBars === undefined
          ? {}
          : { errorBars: alignedErrorBars }),
      };
    });

    if (group.kind === "pie") {
      const normalized = normalizeCircularLeaderLines(
        group.kind,
        normalizedSeries,
        group.dataLabels,
      );
      const pieLabels = narrowGroupDataLabels(normalized.dataLabels, [
        "center",
        "insideEnd",
        "outsideEnd",
        "bestFit",
      ]);
      return {
        ...(group.varyColors === undefined
          ? {}
          : { varyColors: group.varyColors }),
        kind: "pie",
        data: { kind: "shared-categories", categories: domain },
        series: normalized.series,
        ...(group.firstSliceAngle === undefined
          ? {}
          : { firstSliceAngle: group.firstSliceAngle }),
        ...(pieLabels === undefined ? {} : { dataLabels: pieLabels }),
      };
    }

    if (group.kind === "doughnut") {
      const normalized = normalizeCircularLeaderLines(
        group.kind,
        normalizedSeries,
        group.dataLabels,
      );
      const doughnutLabels = narrowGroupDataLabels(normalized.dataLabels, []);
      return {
        ...(group.varyColors === undefined
          ? {}
          : { varyColors: group.varyColors }),
        kind: "doughnut",
        data: { kind: "shared-categories", categories: domain },
        series: normalized.series,
        ...(group.firstSliceAngle === undefined
          ? {}
          : { firstSliceAngle: group.firstSliceAngle }),
        ...(group.holeSize === undefined ? {} : { holeSize: group.holeSize }),
        ...(doughnutLabels === undefined
          ? {}
          : {
              dataLabels: doughnutLabels as
                | false
                | (Omit<ChartDataLabels, "position"> & {
                    readonly position?: never;
                  }),
            }),
      };
    }

    const [catId, valId] = group.axisIds;
    const catName =
      catId !== undefined && axisById.has(catId)
        ? axisNameById.get(catId)
        : undefined;
    const valName =
      valId !== undefined && axisById.has(valId)
        ? axisNameById.get(valId)
        : undefined;
    const axesRef =
      catName !== undefined && valName !== undefined && catName !== valName
        ? { category: catName, value: valName }
        : undefined;

    if (group.kind === "column" || group.kind === "bar") {
      const commonColBar = {
        ...(group.varyColors === undefined
          ? {}
          : { varyColors: group.varyColors }),
        kind: group.kind,
        data: { kind: "shared-categories" as const, categories: domain },
        series: normalizedSeries,
        ...(axesRef === undefined ? {} : { axes: axesRef }),
        ...(group.gapWidth === undefined ? {} : { gapWidth: group.gapWidth }),
        ...(group.overlap === undefined ? {} : { overlap: group.overlap }),
      };
      if (group.stacking !== undefined) {
        const stackedLabels = narrowGroupDataLabels(group.dataLabels, [
          "center",
          "insideEnd",
          "insideBase",
        ]);
        return {
          ...commonColBar,
          stacking: group.stacking,
          ...(stackedLabels === undefined ? {} : { dataLabels: stackedLabels }),
        };
      }
      const unstackedLabels = narrowGroupDataLabels(group.dataLabels, [
        "center",
        "insideEnd",
        "insideBase",
        "outsideEnd",
      ]);
      return {
        ...commonColBar,
        ...(unstackedLabels === undefined
          ? {}
          : { dataLabels: unstackedLabels }),
      };
    }

    if (group.kind === "line") {
      const lineLabels = narrowGroupDataLabels(group.dataLabels, [
        "left",
        "right",
        "bottom",
        "top",
        "center",
      ]);
      return {
        ...(group.varyColors === undefined
          ? {}
          : { varyColors: group.varyColors }),
        kind: "line",
        data: { kind: "shared-categories", categories: domain },
        series: normalizedSeries,
        ...(axesRef === undefined ? {} : { axes: axesRef }),
        ...(group.stacking === undefined ? {} : { stacking: group.stacking }),
        ...(lineLabels === undefined ? {} : { dataLabels: lineLabels }),
      };
    }

    const areaLabels = narrowGroupDataLabels(group.dataLabels, []);
    return {
      ...(group.varyColors === undefined
        ? {}
        : { varyColors: group.varyColors }),
      kind: "area",
      data: { kind: "shared-categories", categories: domain },
      series: normalizedSeries,
      ...(axesRef === undefined ? {} : { axes: axesRef }),
      ...(group.stacking === undefined ? {} : { stacking: group.stacking }),
      ...(areaLabels === undefined
        ? {}
        : {
            dataLabels: areaLabels as
              | false
              | (Omit<ChartDataLabels, "position"> & {
                  readonly position?: never;
                }),
          }),
    };
  });

  const groups: ChartGroup[] = [];
  for (const [index, input] of groupInputs.entries()) {
    const result = chartGroupSchema.safeParse(input);
    if (result.success) groups.push(result.data);
    else diagnostics.push({ code: "corrupt-part", category: "corrupt-input", disposition: "omitted", location: { ...chartLocation, xpath: validGroupDrafts[index]!.xpath } });
  }

  return {
    ...(Object.keys(axesRecord).length > 0 ? { axes: axesRecord } : {}),
    groups,
  };
}

const unsupportedChartGroups: ReadonlySet<string> = new Set([
  "area3DChart",
  "bar3DChart",
  "bubbleChart",
  "line3DChart",
  "ofPieChart",
  "pie3DChart",
  "radarChart",
  "stockChart",
  "surfaceChart",
  "surface3DChart",
]);

function consumeChartAlternateContent(ac: XmlElementCursor): boolean {
  const choice = ac.child(MC_NS, "Choice");
  const fallback = ac.child(MC_NS, "Fallback");
  if (choice !== undefined) {
    choice.consumeAttr("Requires");
    const c14Style = choice.child(C14_NS, "style");
    if (c14Style !== undefined) {
      consumeSubtree(c14Style);
      if (fallback !== undefined) consumeSubtree(fallback);
      return true;
    }
  }
  return false;
}

/**
 * Reads a Transitional `<p:graphicFrame>` chart and its `ppt/charts/chart{n}.xml` part into an editable `ChartNode`.
 */
export function readChartGraphicFrame(
  context: ShapeTreeImportContext,
): ShapeTreeImportOutcome {
  const { cursor, part, slideIndex, package: pkg } = context;
  const diagnostics: ImportDiagnostic[] = [];

  const nvGraphicFramePr = cursor.child(P_NS, "nvGraphicFramePr");
  if (nvGraphicFramePr === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part, xpath: cursor.xpath, slideIndex },
    });
    return { diagnostics };
  }

  let objectId: number | undefined;
  let objectName: string | undefined;
  let clickResult: ClickLinkReadResult | undefined;
  const cNvPr = nvGraphicFramePr.child(P_NS, "cNvPr");
  if (cNvPr !== undefined) {
    const rawCNvPr = cNvPr.attrsObject(["id", "name"]);
    const parsedCNvPr = NonVisualIdSchema.safeParse(rawCNvPr);
    if (!parsedCNvPr.success) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { part, xpath: cNvPr.xpath, slideIndex },
        attributeOrElement: "p:cNvPr",
        rawValue: JSON.stringify(rawCNvPr),
      });
    } else {
      objectId = parsedCNvPr.data.id;
      if (
        parsedCNvPr.data.name !== undefined &&
        parsedCNvPr.data.name.trim() !== ""
      ) {
        objectName = parsedCNvPr.data.name;
      }
    }
    const hlinkClick = cNvPr.child(A_NS, "hlinkClick");
    if (hlinkClick !== undefined) {
      clickResult = readClickLink(hlinkClick, context, {
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      });
      diagnostics.push(...clickResult.diagnostics);
    }
  }

  const cNvGraphicFramePr = nvGraphicFramePr.child(P_NS, "cNvGraphicFramePr");
  if (cNvGraphicFramePr !== undefined) {
    const locks = cNvGraphicFramePr.child(A_NS, "graphicFrameLocks");
    if (locks !== undefined) consumeSubtree(locks);
  }

  const chartLocation: ImportLocation = {
    part,
    xpath: cursor.xpath,
    slideIndex,
    ...(objectId === undefined ? {} : { objectId }),
    ...(objectName === undefined ? {} : { objectName }),
  };
  const nvPr = nvGraphicFramePr.child(P_NS, "nvPr");
  const phResult = readNvPrPlaceholder(nvPr, chartLocation, diagnostics);
  if (phResult.kind === "error") {
    return { diagnostics };
  }
  const nativeRef: NativePlaceholderRef | undefined =
    phResult.kind === "ok" ? phResult.nativeRef : undefined;
  const claim =
    nativeRef === undefined
      ? undefined
      : resolvePlaceholderImportClaim({
          context,
          nativeRef,
          objectKind: "chart",
        });
  const matchedKey = claim?.bound === true ? claim.key : undefined;
  const unboundPlaceholder = claim !== undefined && !claim.bound;

  const frameBox = readPlaceholderFrameBox(
    cursor.child(P_NS, "xfrm"),
    claim,
    chartLocation,
    diagnostics,
  );
  if (frameBox === undefined) return { diagnostics };
  // Manual plot layout is relative to the chart frame, so map the frame first.
  const {
    x: boxX,
    y: boxY,
    width: boxWidth,
    height: boxHeight,
  } = context.mapBox?.(frameBox) ?? frameBox;

  const graphic = cursor.child(A_NS, "graphic");
  const graphicData = graphic?.child(A_NS, "graphicData");
  if (graphicData !== undefined) {
    GraphicDataAttrSchema.safeParse(graphicData.attrsObject(["uri"]));
  }
  const cChart = graphicData?.child(C_NS, "chart");
  const rId = cChart?.attr("id", R_NS);
  if (cChart === undefined || rId === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: {
        part,
        xpath: cursor.xpath,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
    });
    return { diagnostics };
  }

  const relsResult = pkg.readRelationships(part);
  diagnostics.push(...relsResult.diagnostics);
  const rel = relsResult.entries.find(
    (entry) =>
      entry.Id === rId &&
      entry.Type === REL_CHART &&
      entry.TargetMode === "Internal",
  );
  if (rel === undefined) {
    diagnostics.push({
      code: "broken-relationship",
      category: "corrupt-input",
      disposition: "omitted",
      location: {
        part,
        xpath: cChart.xpath,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
      relationshipId: rId,
    });
    return { diagnostics };
  }

  const chartPartPath = resolvePartPath(part, rel.Target);
  const chartXml =
    chartPartPath === undefined ? undefined : pkg.readTextPart(chartPartPath);
  if (chartPartPath === undefined || chartXml === undefined) {
    diagnostics.push({
      code: "missing-target-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: {
        part,
        xpath: cChart.xpath,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
      relationshipId: rId,
      targetPart: chartPartPath ?? rel.Target,
    });
    return { diagnostics };
  }

  let chartRootEl: ReturnType<typeof parseXmlPart>;
  try {
    chartRootEl = parseXmlPart(chartPartPath, chartXml);
  } catch {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: {
        part: chartPartPath,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
    });
    return { diagnostics };
  }

  const chartSpace = XmlElementCursor.createRoot(
    chartRootEl,
    chartPartPath,
    "/c:chartSpace",
  );
  chartSpace.consumeAttr("lang", "http://www.w3.org/XML/1998/namespace");

  for (const tag of ["date1904", "lang", "roundedCorners", "style"]) {
    const el = chartSpace.child(C_NS, tag);
    if (el !== undefined) consumeSubtree(el);
  }
  for (const ac of chartSpace.children(MC_NS, "AlternateContent")) {
    consumeChartAlternateContent(ac);
  }
  const chartCtx: ChartImportContext = {
    reportedLabelFallbacks: new Set(),
    location: { ...chartLocation, part: chartPartPath },
    diagnostics,
  };
  const chartRels = pkg.readRelationships(chartPartPath);
  diagnostics.push(...chartRels.diagnostics);
  const themeOverride = readPartThemeOverride(
    pkg,
    chartRels.entries,
    chartCtx.location,
    diagnostics,
  );

  const colorMapElement = chartSpace.child(C_NS, "clrMapOvr");
  let colorMapOverride: ChartProps["colorMapOverride"];
  if (colorMapElement !== undefined) {
    const slotNames = Array.from(colorMapElement.element.attributes)
      .filter((attribute) => !attribute.namespaceURI)
      .map((attribute) => attribute.localName ?? attribute.name);
    const attrs = colorMapElement.attrsObject(slotNames);
    const parsed = colorMapSchema.safeParse(attrs);
    if (parsed.success) {
      colorMapOverride = parsed.data;
    } else {
      const badSlots = parsed.error.issues.flatMap((issue) =>
        issue.code === "unrecognized_keys"
          ? issue.keys
          : [String(issue.path[0])],
      );
      for (const slot of badSlots) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: {
            ...chartCtx.location,
            xpath: `${colorMapElement.xpath}/@${slot}`,
          },
          attributeOrElement: `@${slot}`,
          rawValue: attrs[slot] ?? "",
        });
      }
    }
  }
  const chartTxPr = chartSpace.child(C_NS, "txPr");
  const rawChartStyle =
    chartTxPr === undefined
      ? undefined
      : readChartTextProperties(chartTxPr, chartCtx);
  const chartStyle = normalizeRootChartStyle(
    projectChartStyle(rawChartStyle ?? {}),
  );
  const chartSpPr = readChartSpPr(chartSpace, chartCtx);
  if (chartSpPr !== undefined) consumeSubtree(chartSpPr);
  const externalData = chartSpace.child(C_NS, "externalData");
  if (externalData !== undefined) consumeSubtree(externalData);

  const chartEl = chartSpace.child(C_NS, "chart");
  if (chartEl === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: {
        part: chartPartPath,
        xpath: chartSpace.xpath,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
    });
    return { diagnostics };
  }

  const titleEl = chartEl.child(C_NS, "title");
  const title =
    titleEl === undefined
      ? undefined
      : readChartTitle(titleEl, rawChartStyle, chartCtx, {
          width: boxWidth,
          height: boxHeight,
        });
  const autoTitleDeleted = chartEl.child(C_NS, "autoTitleDeleted");
  if (autoTitleDeleted !== undefined) consumeSubtree(autoTitleDeleted);
  const pivotFmts = chartEl.child(C_NS, "pivotFmts");
  if (pivotFmts !== undefined) consumeSubtree(pivotFmts);

  let legend: ChartProps["legend"];
  const legendEl = chartEl.child(C_NS, "legend");
  const entries: Record<number, ChartLegendEntryConfig> = {};
  if (legendEl !== undefined) {
    const posVal = readValAttr(legendEl.child(C_NS, "legendPos"));
    const position =
      (posVal === undefined
        ? undefined
        : chartLegendPositionFromNative[posVal]) ?? "right";
    const frame = readFloatingFrame(
      legendEl,
      { width: boxWidth, height: boxHeight },
      chartCtx,
    );
    const txPr = legendEl.child(C_NS, "txPr");
    const textStyle =
      txPr === undefined ? undefined : readChartTextProperties(txPr, chartCtx);
    const style = diffNativeChartStyle(textStyle, rawChartStyle);
    for (const entry of legendEl.children(C_NS, "legendEntry")) {
      const index = readIntVal(entry.child(C_NS, "idx"));
      const hidden = readBoolVal(entry.child(C_NS, "delete"), true);
      const entryTx = entry.child(C_NS, "txPr");
      const entryStyle =
        entryTx === undefined
          ? undefined
          : diffNativeChartStyle(
              readChartTextProperties(entryTx, chartCtx),
              cascadeChartStyle(rawChartStyle, textStyle),
            );
      if (index !== undefined && index >= 0) {
        if (hidden !== undefined) entries[index] = { hidden };
        else if (entryStyle !== undefined)
          entries[index] = { style: entryStyle };
      }
    }
    legend = { position, ...frame, ...(style === undefined ? {} : { style }) };
  }

  const plotVisOnly = chartEl.child(C_NS, "plotVisOnly");
  if (plotVisOnly !== undefined) consumeSubtree(plotVisOnly);

  const dispParsed = DispBlanksAsSchema.safeParse(
    chartEl.child(C_NS, "dispBlanksAs")?.attrsObject(["val"]) ?? {},
  );
  let displayBlanksAs: ChartDisplayBlanksAs | undefined = dispParsed.success
    ? dispParsed.data.val
    : undefined;

  const showDLblsOverMax = chartEl.child(C_NS, "showDLblsOverMax");
  if (showDLblsOverMax !== undefined) consumeSubtree(showDLblsOverMax);

  const chartExtLst = chartEl.child(C_NS, "extLst");
  if (chartExtLst !== undefined) {
    for (const extEntry of chartExtLst.children(C_NS, "ext")) {
      const uri = extEntry.attr("uri");
      if (
        uri === WPS_CHART_PROPS_EXT_URI ||
        directElementChild(extEntry.element, WPS_ET_NS, "chartProps") !==
          undefined
      ) {
        consumeSubtree(extEntry);
      }
    }
  }

  const plotAreaEl = chartEl.child(C_NS, "plotArea");
  if (plotAreaEl === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: {
        part: chartPartPath,
        xpath: chartEl.xpath,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
    });
    return { diagnostics };
  }

  const plotLayout = readFrameLayout(
    plotAreaEl,
    { width: boxWidth, height: boxHeight },
    true,
  );
  const plotShape = readFrameShape(plotAreaEl, chartCtx);
  const plotArea =
    plotLayout?.width === undefined || plotLayout.height === undefined
      ? Object.keys(plotShape).length > 0
        ? plotShape
        : undefined
      : {
          ...plotShape,
          layout: {
            ...plotLayout,
            width: plotLayout.width,
            height: plotLayout.height,
          },
        };

  const groupDrafts: ImportedGroupDraft[] = [];
  const importedAxes: ImportedAxisRecord[] = [];
  const unsupportedAxisIds = new Set<number>();
  let omittedUnsupportedGroup = false;
  for (const child of plotAreaEl.remainingElementChildren()) {
    if (child.namespaceUri !== C_NS) continue;
    if (child.localName === "catAx") {
      const ax = readAxisElement(child, "category", rawChartStyle, chartCtx);
      if (ax !== undefined) importedAxes.push(ax);
      continue;
    }
    if (child.localName === "valAx") {
      const ax = readAxisElement(child, "value", rawChartStyle, chartCtx);
      if (ax !== undefined) importedAxes.push(ax);
      continue;
    }
    const group = readChartGroupElement(child, rawChartStyle, chartCtx);
    if (group !== undefined) {
      groupDrafts.push(group);
      continue;
    }
    if (child.localName === "dateAx" || child.localName === "serAx") {
      const id = readIntVal(child.child(C_NS, "axId"));
      if (id !== undefined) unsupportedAxisIds.add(id);
      consumeSubtree(child);
    } else if (unsupportedChartGroups.has(child.localName)) {
      omittedUnsupportedGroup = true;
      consumeSubtree(child);
    }
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: {
        part: chartPartPath,
        xpath: child.xpath,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
      namespaceUri: child.namespaceUri,
      localName: child.localName,
    });
  }

  for (const unconsumed of chartSpace.collectUnconsumed()) {
    diagnostics.push({
      code: "unconsumed-xml",
      category: "unsupported",
      disposition: "omitted",
      kind: unconsumed.kind,
      location: {
        ...unconsumed.location,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
      namespaceUri: unconsumed.namespaceUri,
      localName: unconsumed.localName,
    });
  }

  if (groupDrafts.length === 0) {
    if (omittedUnsupportedGroup) return { diagnostics };
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: {
        part: chartPartPath,
        xpath: plotAreaEl.xpath,
        slideIndex,
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      },
    });
    return { diagnostics };
  }

  const { axes, groups } = buildChartAxesAndGroups(
    groupDrafts,
    importedAxes,
    unsupportedAxisIds,
    {
      part: chartPartPath,
      xpath: plotAreaEl.xpath,
      slideIndex,
      ...(objectId === undefined ? {} : { objectId }),
      ...(objectName === undefined ? {} : { objectName }),
    },
    diagnostics,
  );
  if (groups.length === 0) {
    return { diagnostics };
  }

  if (typeof legend === "object") {
    const group = groups[0];
    if (
      group?.kind === "doughnut" &&
      group.data.kind === "independent-categories"
    ) {
      const first = group.series[0];
      const firstCount =
        first !== undefined && "categories" in first
          ? first.categories.length
          : 0;
      const maxCount = Math.max(
        firstCount,
        ...group.series.map((series) =>
          "categories" in series ? series.categories.length : 0,
        ),
      );
      for (let index = firstCount; index < maxCount; index++) {
        // Extra slices on later rings are hidden natively to keep the first ring's legend.
        if (entries[index]?.hidden === true) delete entries[index];
      }
    }
    if (Object.keys(entries).length > 0) legend = { ...legend, entries };
    else if (Object.keys(legend).length === 1) legend = legend.position;
  }

  if (displayBlanksAs !== undefined && !supportsBlankValues(groups, displayBlanksAs)) {
    displayBlanksAs = undefined;
  }

  const appearance = {
    ...(themeOverride === undefined ? {} : { themeOverride }),
    ...(colorMapOverride === undefined ? {} : { colorMapOverride }),
    ...(objectName === undefined ? {} : { name: objectName }),
    ...(matchedKey === undefined ? {} : { placeholder: matchedKey }),
    ...(clickResult?.link === undefined ? {} : { link: clickResult.link }),
    ...(title === undefined ? {} : { title }),
    style: {
      position: "absolute" as const,
      left: boxX,
      top: boxY,
      width: boxWidth,
      height: boxHeight,
      ...chartStyle,
    },
    ...(legend === undefined ? {} : { legend }),
    ...(plotArea === undefined ? {} : { plotArea }),
  };

  if (unboundPlaceholder) {
    emitPlaceholderUnbindDiagnostic({
      diagnostics,
      location: chartLocation,
      retainedAs: "chart",
    });
  }

  const circular = groups.find((group) => group.kind === "pie" || group.kind === "doughnut");
  if (circular !== undefined && (groups.length !== 1 || axes !== undefined)) {
    diagnostics.push({ code: "corrupt-part", category: "corrupt-input", disposition: "omitted", location: chartLocation });
    return { diagnostics };
  }
  const node = circular !== undefined
    ? createChartNode({ ...appearance, groups: [circular], ...(displayBlanksAs === "span" || displayBlanksAs === undefined ? {} : { displayBlanksAs }) })
    : createChartNode({ ...appearance, groups: groups.filter((group) => group.kind !== "pie" && group.kind !== "doughnut"), ...(axes === undefined ? {} : { axes }), ...(displayBlanksAs === undefined ? {} : { displayBlanksAs }) });
  attachDeferredSlideLink(node, clickResult?.deferredSlideLink, context);
  return {
    node,
    diagnostics,
  };
}

/** Shape-tree import handler wired into free chart canvas mechanisms. */
export const chartImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "graphicFrame",
  matches: (cursor) =>
    isChartGraphicFrame(cursor) && !isPlaceholderGraphicFrameElement(cursor),
  read: readChartGraphicFrame,
  groupMember: true,
};

/** Shape-tree import handler wired into `chartPlaceholderMechanism` for placeholder-bound charts. */
export const chartPlaceholderImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "graphicFrame",
  matches: (cursor) =>
    isChartGraphicFrame(cursor) && isPlaceholderGraphicFrameElement(cursor),
  read: readChartGraphicFrame,
};
