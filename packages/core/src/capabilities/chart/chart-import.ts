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
  type NativePlaceholderRef,
} from "#/kernel/capability.ts";
import {
  A_NS,
  C_NS,
  MC_NS,
  ooxmlNonNegativeIntSchema,
  P_NS,
  REL_CHART,
  readPartThemeOverride,
  R_NS,
  XmlElementCursor,
  parseXmlPart,
  resolvePartPath,
  type ImportDiagnostic,
  type ImportLocation,
  type ShapeTreeImportContext,
  type ShapeTreeImportHandler,
  type ShapeTreeImportOutcome,
} from "#/kernel/pptx-read/index.ts";
import { isCircularGroup } from "#chart/circular-kind.ts";

import { supportsBlankValues } from "./blank-values.ts";
import { createChartNode } from "./chart-declaration.ts";
import {
  C14_NS,
  WPS_ET_NS,
  WPS_CHART_PROPS_EXT_URI,
  directElementChild,
  consumeSubtree,
  readValAttr,
  readBoolVal,
  readIntVal,
  readFloatVal,
  readFrameShape,
  readChartSpPr,
  consumeBenignChartSpPr,
  readLineFromSpPr,
  type GroupImportAxes,
  type ChartImportContext,
  type NativeChartTextStyle,
  cascadeChartStyle,
  projectChartStyle,
  diffNativeChartStyle,
  readChartRunProperties,
  readChartTextBodyStyle,
  readChartParagraphStyle,
  readChartTextProperties,
} from "./chart-import-fields.ts";
import {
  chartAxisPositionFromNative,
  chartLegendPositionFromNative,
} from "./chart-labels.ts";
import {
  displayUnitFactors,
  type ChartDisplayUnits,
  type ChartDisplayUnit,
} from "./chart-schema-fields.ts";
import { supportsDataTable } from "./chart-schemas.ts";
import {
  chartGroupSchema,
  type ChartFrameLayout,
  type ChartLegendEntryConfig,
  type ChartAxes,
  type ChartAxis,
  type ChartAxisCrossing,
  type ChartAxisPosition,
  type ChartDisplayBlanksAs,
  type ChartGroup,
  type ChartKind,
  type ChartLine,
  type ChartProps,
  type ChartTextStyle,
  type ChartTickLabelPosition,
  type ChartTickMark,
  type ChartTitle,
} from "./chart-schemas.ts";
import type { PolarCategoryAxis, PolarValueAxis } from "./chart-types.ts";
import { isoFromSerial, type ChartTimeUnit } from "./date-axis.ts";
import {
  readBarColumnGroup,
  buildBarColumnGroup,
} from "./groups/bar-column/import.ts";
import { buildBubbleGroup, readBubbleGroup } from "./groups/bubble/import.ts";
import { bubbleSizeReader } from "./groups/bubble/workbook-import.ts";
import { visitChartGroup } from "./groups/families.ts";
import {
  readLineAreaGroup,
  buildLineAreaGroup,
} from "./groups/line-area/import.ts";
import { readOfPieGroup, buildOfPieGroup } from "./groups/of-pie/import.ts";
import {
  readPieDoughnutGroup,
  buildPieDoughnutGroup,
} from "./groups/pie-doughnut/import.ts";
import { readRadarGroup, buildRadarGroup } from "./groups/radar/import.ts";
import {
  readScatterGroup,
  buildScatterGroup,
} from "./groups/scatter/import.ts";
import { buildStockGroup, readStockGroup } from "./groups/stock/import.ts";
import { openEmbeddedWorkbook } from "./workbook-import.ts";

const NonVisualIdSchema = z.object({
  id: ooxmlNonNegativeIntSchema,
  name: z.string().optional(),
});

const GraphicDataAttrSchema = z.object({
  uri: z.string().min(1),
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
/** Side-effect-free predicate matching `<p:graphicFrame>` elements containing DrawingML charts. */
export function isChartGraphicFrame(cursor: XmlElementCursor): boolean {
  const graphic = directElementChild(cursor.element, A_NS, "graphic");
  if (graphic === undefined) return false;
  const graphicData = directElementChild(graphic, A_NS, "graphicData");
  if (graphicData === undefined) return false;
  return graphicData.getAttribute("uri") === C_NS;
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

// Allow 1e-6 float rounding past 1.0 in ECMA-376 edge mode before clamping to the box edge.
const EDGE_MODE_BOUND_TOLERANCE = 1e-6;

function resolveFrameExtent(
  originFraction: number,
  extentValue: number | undefined,
  mode: string | undefined,
  originPx: number,
  boxPx: number,
):
  | { readonly ok: true; readonly value: number | undefined }
  | { readonly ok: false } {
  if (mode !== undefined && mode !== "factor" && mode !== "edge") {
    return { ok: false };
  }
  if (extentValue === undefined) {
    return { ok: true, value: undefined };
  }
  if (mode === "edge") {
    if (
      extentValue <= originFraction ||
      extentValue > 1 + EDGE_MODE_BOUND_TOLERANCE
    ) {
      return { ok: false };
    }
  } else if (extentValue <= 0) {
    return { ok: false };
  }
  const fraction = mode === "edge" ? extentValue - originFraction : extentValue;
  let extent = Math.min(boxPx - originPx, fraction * boxPx);
  // Prevent 1-ULP IEEE-754 rounding from making originPx + extent exceed boxPx.
  if (originPx + extent > boxPx) {
    extent -= originPx + extent - boxPx;
  }
  return extent > 0 && Number.isFinite(extent)
    ? { ok: true, value: extent }
    : { ok: false };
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
    x === undefined ||
    y === undefined ||
    x < 0 ||
    y < 0 ||
    x >= 1 ||
    y >= 1
  )
    return undefined;
  const left = x * box.width;
  const top = y * box.height;
  if (left >= box.width || top >= box.height) return undefined;
  const width = resolveFrameExtent(x, w, wMode, left, box.width);
  const height = resolveFrameExtent(y, h, hMode, top, box.height);
  if (!width.ok || !height.ok) return undefined;
  return {
    left,
    top,
    ...(width.value === undefined ? {} : { width: width.value }),
    ...(height.value === undefined ? {} : { height: height.value }),
  };
}
type FloatingFrameDefaults = {
  readonly width: number;
  readonly height: number;
  readonly omittedOverlay: boolean;
};

function readFloatingFrame(
  host: XmlElementCursor,
  defaults: FloatingFrameDefaults,
  ctx: ChartImportContext,
) {
  const layout = readFrameLayout(host, defaults);
  const overlayEl = host.child(C_NS, "overlay");
  const overlay =
    overlayEl === undefined
      ? defaults.omittedOverlay
      : readBoolVal(overlayEl, true);
  return {
    ...readFrameShape(host, ctx),
    ...(layout === undefined ? {} : { layout }),
    ...(overlay === true ? { overlay } : {}),
  };
}

function readChartTitle(
  titleCursor: XmlElementCursor,
  inheritedStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
  defaults?: FloatingFrameDefaults,
): ChartTitle | undefined {
  const frame =
    defaults === undefined ? {} : readFloatingFrame(titleCursor, defaults, ctx);
  if (defaults === undefined) {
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

type ImportedAxisRecord = {
  readonly tickLabelSkip?: number;
  readonly tickMarkSkip?: number;
  readonly labelOffset?: number;
  readonly crossBetween?: "between" | "midCategory";
  readonly displayUnits?: ChartDisplayUnits;
  readonly id: number;
  readonly kind: ChartAxis["kind"];
  readonly baseUnit?: ChartTimeUnit;
  readonly majorTimeUnit?: ChartTimeUnit;
  readonly minorTimeUnit?: ChartTimeUnit;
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
  kind: ChartAxis["kind"],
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
    if (kind !== "category") {
      logBase = readFloatVal(scaling.child(C_NS, "logBase"));
      const bound = (tag: "min" | "max") => {
        const child = scaling.child(C_NS, tag);
        const value = readFloatVal(child);
        if (kind !== "date" || !child || value === undefined) return value;
        const serial = value + ctx.dateOffset;
        if (isoFromSerial(serial) === undefined || !Number.isInteger(serial))
          ctx.diagnostics.push({
            code: "invalid-xml-value",
            category: "corrupt-input",
            disposition: "recovered",
            location: { ...ctx.location, xpath: child.xpath },
            attributeOrElement: "@val",
            rawValue: String(value),
          });
        return serial;
      };
      min = bound("min");
      max = bound("max");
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
      kind !== "category" &&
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

  const timeUnit = (tag: string) => {
    const raw = readValAttr(axisCursor.child(C_NS, tag));
    return raw === "days" || raw === "months" || raw === "years"
      ? raw
      : undefined;
  };
  const baseUnit = timeUnit("baseTimeUnit"),
    majorTimeUnit = timeUnit("majorTimeUnit"),
    minorTimeUnit = timeUnit("minorTimeUnit");
  const majorUnit =
    kind !== "category"
      ? readFloatVal(axisCursor.child(C_NS, "majorUnit"))
      : undefined;
  const minorUnit =
    kind !== "category"
      ? readFloatVal(axisCursor.child(C_NS, "minorUnit"))
      : undefined;

  const cross = readValAttr(axisCursor.child(C_NS, "crossBetween"));
  const crossBetween =
    cross === "midCat"
      ? "midCategory"
      : cross === "between"
        ? "between"
        : undefined;
  const tickLabelSkip = readIntVal(axisCursor.child(C_NS, "tickLblSkip"));
  const tickMarkSkip = readIntVal(axisCursor.child(C_NS, "tickMarkSkip"));
  const labelOffset = readIntVal(axisCursor.child(C_NS, "lblOffset"));
  const units = axisCursor.child(C_NS, "dispUnits");
  const builtin = units && readValAttr(units.child(C_NS, "builtInUnit"));
  const unit =
    builtin && Object.hasOwn(displayUnitFactors, builtin)
      ? (builtin as ChartDisplayUnit)
      : undefined;
  const label = units?.child(C_NS, "dispUnitsLbl");
  const displayLabel = label && readChartTitle(label, rawAxisStyle, ctx);
  const displayTitle =
    typeof displayLabel === "string" ? displayLabel : displayLabel?.text;
  const displayUnits =
    unit && (displayTitle ? { unit, title: displayTitle } : unit);
  for (const tag of ["auto", "lblAlgn", "noMultiLvlLbl"]) {
    const el = axisCursor.child(C_NS, tag);
    if (el !== undefined) consumeSubtree(el);
  }

  return {
    id,
    kind,
    ...(crossBetween && { crossBetween }),
    ...(displayUnits && { displayUnits }),
    ...(tickLabelSkip !== undefined &&
      tickLabelSkip >= 1 &&
      tickLabelSkip <= 2147483647 && { tickLabelSkip }),
    ...(tickMarkSkip !== undefined &&
      tickMarkSkip >= 1 &&
      tickMarkSkip <= 2147483647 && { tickMarkSkip }),
    ...(labelOffset !== undefined &&
      labelOffset >= 0 &&
      labelOffset <= 1000 &&
      labelOffset !== 100 && { labelOffset }),
    ...(baseUnit && { baseUnit }),
    ...(majorTimeUnit && { majorTimeUnit }),
    ...(minorTimeUnit && { minorTimeUnit }),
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

/** Native bar direction selects the public column or bar kind inside its family. */
type NativeGroupName =
  | `${Exclude<ChartKind, "column" | "pieOfPie" | "barOfPie">}Chart`
  | "ofPieChart";
const nativeGroupReaders = {
  stockChart: readStockGroup,
  ofPieChart: readOfPieGroup,
  radarChart: readRadarGroup,
  bubbleChart: readBubbleGroup,
  barChart: readBarColumnGroup,
  lineChart: readLineAreaGroup,
  areaChart: readLineAreaGroup,
  pieChart: readPieDoughnutGroup,
  doughnutChart: readPieDoughnutGroup,
  scatterChart: readScatterGroup,
} satisfies Record<
  NativeGroupName,
  (
    group: XmlElementCursor,
    style: NativeChartTextStyle | undefined,
    ctx: ChartImportContext,
  ) => unknown
>;
type ImportedGroupDraft = ReturnType<
  (typeof nativeGroupReaders)[NativeGroupName]
>;
function isNativeGroupName(name: string): name is NativeGroupName {
  return Object.hasOwn(nativeGroupReaders, name);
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

function buildChartAxesAndGroups(
  groupDrafts: readonly ImportedGroupDraft[],
  importedAxes: readonly ImportedAxisRecord[],
  unsupportedAxisIds: ReadonlySet<number>,
  dateOffset: number,
  chartLocation: ImportLocation,
  diagnostics: ImportDiagnostic[],
  readWorkbookNumericRange?: (formula: string) => readonly string[] | undefined,
): { readonly axes?: ChartAxes; readonly groups: readonly ChartGroup[] } {
  const axisById = new Map(importedAxes.map((ax) => [ax.id, ax]));
  const axisDirectionById = new Map<number, "horizontal" | "vertical">();
  const referencedAxisIds = new Set<number>();
  const validGroupDrafts: ImportedGroupDraft[] = [];

  for (const group of groupDrafts) {
    const needsAxes = !isCircularGroup(group);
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
    const firstKind =
      group.kind === "scatter" || group.kind === "bubble"
        ? "value"
        : group.kind !== "radar" && firstAxis?.kind === "date"
          ? "date"
          : "category";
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
    let resolvedGroup = group;
    if (
      firstKind === "date" &&
      group.kind !== "scatter" &&
      group.kind !== "bubble" &&
      readWorkbookNumericRange !== undefined &&
      group.series.every((item) =>
        item.nativeCategories.every((value) => value.trim() === ""),
      )
    ) {
      const recoveredSeries = group.series.map((item) => {
        if (item.categoryFormula === undefined) return item;
        const fallback = readWorkbookNumericRange(item.categoryFormula);
        return fallback === undefined
          ? item
          : { ...item, nativeCategories: fallback, categories: fallback };
      });
      if (recoveredSeries.some((item, i) => item !== group.series[i])) {
        resolvedGroup = { ...group, series: recoveredSeries };
      }
    }
    const emptyDates =
      firstKind === "date" &&
      resolvedGroup.kind !== "scatter" &&
      resolvedGroup.kind !== "bubble" &&
      !resolvedGroup.series.some((item) =>
        item.nativeCategories.some(
          (value) =>
            value.trim() !== "" &&
            isoFromSerial(Number(value) + dateOffset) !== undefined,
        ),
      );
    if (
      (resolvedGroup.kind === "stock" &&
        resolvedGroup.series.length !== 3 &&
        resolvedGroup.series.length !== 4) ||
      resolvedGroup.series.length === 0 ||
      (needsAxes && brokenAxes) ||
      emptyDates
    ) {
      diagnostics.push({
        code: "corrupt-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...chartLocation, xpath: resolvedGroup.xpath },
      });
      continue;
    }
    if (!needsAxes) {
      validGroupDrafts.push(resolvedGroup);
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
    validGroupDrafts.push(resolvedGroup);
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
    if (isCircularGroup(group)) continue;
    if (group.kind === "scatter" || group.kind === "bubble") {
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
      axesRecord[name] = {
        kind: "category",
        ...common,
        ...(ax.tickLabelSkip && { tickLabelSkip: ax.tickLabelSkip }),
        ...(ax.tickMarkSkip && { tickMarkSkip: ax.tickMarkSkip }),
        ...(ax.labelOffset !== undefined && { labelOffset: ax.labelOffset }),
      };
    } else if (ax.kind === "date") {
      const min = ax.min === undefined ? undefined : isoFromSerial(ax.min);
      const max = ax.max === undefined ? undefined : isoFromSerial(ax.max);
      axesRecord[name] = {
        kind: "date",
        ...common,
        min,
        max: min && max && min >= max ? undefined : max,
        numberFormat: ax.numberFormat,
        baseUnit: ax.baseUnit,
        majorUnit: ax.majorUnit,
        minorUnit: ax.minorUnit,
        majorTimeUnit: ax.majorTimeUnit,
        minorTimeUnit: ax.minorTimeUnit,
      };
    } else {
      axesRecord[name] = {
        kind: "value",
        ...common,
        ...(ax.crossBetween && { crossBetween: ax.crossBetween }),
        ...(ax.displayUnits && { displayUnits: ax.displayUnits }),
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
      group.kind === "bubble" ||
      isCircularGroup(group)
    ) {
      continue;
    }
    const catId = group.axisIds[0];
    if (catId === undefined || sharedDomainByCatAxis.has(catId)) continue;
    const date = axisById.get(catId)?.kind === "date";
    const nonEmpty = group.series.find((s) =>
      date
        ? s.nativeCategories.some(
            (value) =>
              value.trim() !== "" &&
              isoFromSerial(Number(value) + dateOffset) !== undefined,
          )
        : s.categories.length > 0,
    );
    if (nonEmpty !== undefined) {
      sharedDomainByCatAxis.set(
        catId,
        date ? nonEmpty.nativeCategories : nonEmpty.categories,
      );
    }
  }

  const context = {
    axisNameById,
    dateOffset,
    dateAxisIds: new Set(
      importedAxes
        .filter((axis) => axis.kind === "date")
        .map((axis) => axis.id),
    ),
    sharedDomainByCatAxis,
    chartLocation,
    diagnostics,
  };
  const groups: ChartGroup[] = [];
  for (const group of validGroupDrafts) {
    const input = visitChartGroup<ImportedGroupDraft, GroupImportAxes, unknown>(
      group,
      context,
      {
        "bar-column": buildBarColumnGroup,
        "line-area": buildLineAreaGroup,
        "of-pie": buildOfPieGroup,
        "pie-doughnut": buildPieDoughnutGroup,
        stock: buildStockGroup,
        radar: buildRadarGroup,
        bubble: buildBubbleGroup,
        scatter: buildScatterGroup,
      },
    );
    const result = chartGroupSchema.safeParse(input);
    if (result.success) groups.push(result.data);
    else
      diagnostics.push({
        code: "corrupt-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...chartLocation, xpath: group.xpath },
      });
  }

  return {
    ...(Object.keys(axesRecord).length > 0 ? { axes: axesRecord } : {}),
    groups,
  };
}

const unsupportedChartGroups: ReadonlySet<string> = new Set([
  "area3DChart",
  "bar3DChart",
  "line3DChart",
  "pie3DChart",
  "surfaceChart",
  "surface3DChart",
]);

function readChartStyleNumber(host: XmlElementCursor): number | undefined {
  const style = host.child(C14_NS, "style");
  if (style === undefined) return undefined;
  const number = readIntVal(style) ?? 0;
  consumeSubtree(style);
  return number;
}

function hasModernChartStyle(chartSpace: XmlElementCursor): boolean {
  let modern = (readChartStyleNumber(chartSpace) ?? 0) >= 101;
  for (const content of chartSpace.children(MC_NS, "AlternateContent")) {
    let hasStyleChoice = false;
    for (const choice of content.children(MC_NS, "Choice")) {
      choice.consumeAttr("Requires");
      const number = readChartStyleNumber(choice);
      if (number === undefined) continue;
      hasStyleChoice = true;
      if (number >= 101) modern = true;
    }
    const fallback = content.child(MC_NS, "Fallback");
    if (hasStyleChoice && fallback !== undefined) consumeSubtree(fallback);
  }
  return modern;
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
      (entry.Type === REL_CHART ||
        entry.Type ===
          "http://schemas.microsoft.com/office/2014/relationships/chartEx") &&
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

  if (
    chartRootEl.localName === "chartSpace" &&
    chartRootEl.namespaceURI ===
      "http://schemas.microsoft.com/office/drawing/2014/chartex"
  ) {
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: {
        ...chartLocation,
        part: chartPartPath,
        xpath: "/cx:chartSpace",
      },
      namespaceUri: chartRootEl.namespaceURI,
      localName: chartRootEl.localName,
    });
    return { diagnostics };
  }
  if (rel.Type !== REL_CHART) {
    diagnostics.push({
      code: "broken-relationship",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...chartLocation, xpath: cChart.xpath },
      relationshipId: rId,
    });
    return { diagnostics };
  }

  if (
    chartRootEl.localName !== "chartSpace" ||
    chartRootEl.namespaceURI !== C_NS
  ) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...chartLocation, part: chartPartPath, xpath: "/" },
    });
    return { diagnostics };
  }
  const chartSpace = XmlElementCursor.createRoot(
    chartRootEl,
    chartPartPath,
    "/c:chartSpace",
  );
  chartSpace.consumeAttr("lang", "http://www.w3.org/XML/1998/namespace");

  const dateOffset = readBoolVal(chartSpace.child(C_NS, "date1904"), true)
    ? 1462
    : 0;
  for (const tag of ["lang", "roundedCorners", "style"]) {
    const el = chartSpace.child(C_NS, tag);
    if (el !== undefined) consumeSubtree(el);
  }
  // Legacy charts and modern Office styles use different defaults for an absent overlay element.
  const floatingFrameDefaults: FloatingFrameDefaults = {
    width: boxWidth,
    height: boxHeight,
    omittedOverlay: !hasModernChartStyle(chartSpace),
  };
  const chartRels = pkg.readRelationships(chartPartPath);
  diagnostics.push(...chartRels.diagnostics);
  const externalData = chartSpace.child(C_NS, "externalData");
  const workbookId = externalData?.attr("id", R_NS);
  if (externalData !== undefined) consumeSubtree(externalData);
  const workbook = openEmbeddedWorkbook(() => {
    const rel = chartRels.entries.find(
      (r) =>
        r.Id === workbookId &&
        r.Type === `${R_NS}/package` &&
        r.TargetMode === "Internal",
    );
    const path = rel && resolvePartPath(chartPartPath, rel.Target);
    return path ? pkg.readDetachedBytes(path) : undefined;
  });
  const chartCtx: ChartImportContext = {
    dateOffset,
    reportedLabelFallbacks: new Set(),
    location: { ...chartLocation, part: chartPartPath },
    diagnostics,
    readBubbleSize: bubbleSizeReader(workbook),
    readWorkbookNumericRange: workbook.readNumericRange,
  };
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
      : readChartTitle(titleEl, rawChartStyle, chartCtx, floatingFrameDefaults);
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
    const frame = readFloatingFrame(legendEl, floatingFrameDefaults, chartCtx);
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

  const tableElement = plotAreaEl.child(C_NS, "dTable");
  const readTable = (table: XmlElementCursor) => {
    const shape = readFrameShape(table, chartCtx);
    const tx = table.child(C_NS, "txPr");
    const style =
      tx === undefined
        ? undefined
        : diffNativeChartStyle(
            readChartTextProperties(tx, chartCtx),
            rawChartStyle,
          );
    return {
      showHorzBorder:
        readBoolVal(table.child(C_NS, "showHorzBorder"), true) ?? false,
      showVertBorder:
        readBoolVal(table.child(C_NS, "showVertBorder"), true) ?? false,
      showOutline: readBoolVal(table.child(C_NS, "showOutline"), true) ?? false,
      showKeys: readBoolVal(table.child(C_NS, "showKeys"), true) ?? false,
      ...("border" in shape && typeof shape.border === "object"
        ? { line: shape.border }
        : {}),
      ...(style === undefined ? {} : { style }),
    };
  };
  const dataTable =
    tableElement === undefined ? undefined : readTable(tableElement);
  const groupDrafts: ImportedGroupDraft[] = [];
  const importedAxes: ImportedAxisRecord[] = [];
  const unsupportedAxisIds = new Set<number>();
  let omittedUnsupportedGroup = false;
  for (const child of plotAreaEl.remainingElementChildren()) {
    if (child.namespaceUri !== C_NS) continue;
    if (child.localName === "catAx" || child.localName === "dateAx") {
      const ax = readAxisElement(
        child,
        child.localName === "dateAx" ? "date" : "category",
        rawChartStyle,
        chartCtx,
      );
      if (ax !== undefined) importedAxes.push(ax);
      continue;
    }
    if (child.localName === "valAx") {
      const ax = readAxisElement(child, "value", rawChartStyle, chartCtx);
      if (ax !== undefined) importedAxes.push(ax);
      continue;
    }
    if (isNativeGroupName(child.localName)) {
      groupDrafts.push(
        nativeGroupReaders[child.localName](child, rawChartStyle, chartCtx),
      );
      continue;
    }
    if (child.localName === "serAx") {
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
    dateOffset,
    {
      part: chartPartPath,
      xpath: plotAreaEl.xpath,
      slideIndex,
      ...(objectId === undefined ? {} : { objectId }),
      ...(objectName === undefined ? {} : { objectName }),
    },
    diagnostics,
    chartCtx.readWorkbookNumericRange,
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

  if (
    displayBlanksAs !== undefined &&
    !supportsBlankValues(groups, displayBlanksAs)
  ) {
    displayBlanksAs = undefined;
  }

  if (tableElement !== undefined && !supportsDataTable(groups)) {
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: { ...chartLocation, xpath: tableElement.xpath },
      namespaceUri: C_NS,
      localName: "dTable",
    });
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

  const radar = groups.filter((group) => group.kind === "radar");
  const firstRadar = radar[0];
  if (firstRadar !== undefined) {
    if (
      radar.length !== groups.length ||
      Object.keys(axes ?? {}).length !== 2
    ) {
      diagnostics.push({
        code: "corrupt-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: chartLocation,
      });
      return { diagnostics };
    }
    const polarAxes: Record<string, PolarCategoryAxis | PolarValueAxis> = {};
    for (const [name, axis] of Object.entries(axes ?? {})) {
      if (axis.kind === "date") continue;
      const {
        position: _position,
        crosses: _crosses,
        crossesAt: _crossesAt,
        ...common
      } = axis;
      if (common.kind === "value") {
        const { crossBetween: _crossBetween, ...value } = common;
        polarAxes[name] = { ...value, gridlines: value.gridlines ?? false };
      } else {
        polarAxes[name] = { ...common, gridlines: common.gridlines ?? false };
      }
    }
    const node = createChartNode({
      ...appearance,
      axes: polarAxes,
      groups: [firstRadar, ...radar.slice(1)],
      ...(displayBlanksAs === "gap" || displayBlanksAs === "zero"
        ? { displayBlanksAs }
        : {}),
    });
    attachDeferredSlideLink(node, clickResult?.deferredSlideLink, context);
    return { node, diagnostics };
  }
  const circular = groups.find(isCircularGroup);
  if (circular !== undefined && (groups.length !== 1 || axes !== undefined)) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: chartLocation,
    });
    return { diagnostics };
  }
  const node =
    circular !== undefined
      ? createChartNode({
          ...appearance,
          groups: [circular],
          ...(displayBlanksAs === "span" || displayBlanksAs === undefined
            ? {}
            : { displayBlanksAs }),
        })
      : dataTable !== undefined && supportsDataTable(groups)
        ? createChartNode({
            ...appearance,
            groups,
            axes,
            dataTable,
            ...(displayBlanksAs === undefined ? {} : { displayBlanksAs }),
          })
        : createChartNode({
            ...appearance,
            groups: groups.filter(
              (group) => !isCircularGroup(group) && group.kind !== "radar",
            ),
            ...(axes === undefined ? {} : { axes }),
            ...(displayBlanksAs === undefined ? {} : { displayBlanksAs }),
          });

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
