import { A_NS, C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  readCategoryGroup,
  normalizeCategoryData,
  normalizeCircularLeaderLines,
} from "../../chart-import-category.ts";
import {
  narrowGroupDataLabels,
  readValAttr,
  readFloatVal,
  readIntVal,
  type GroupImportAxes,
  type ChartImportContext,
  type NativeChartTextStyle,
} from "../../chart-import-fields.ts";
import { readAnalysisLine } from "../../native-analysis-lines.ts";
import type { OfPieSplit } from "./types.ts";

function readSplit(node: XmlElementCursor, count: number): OfPieSplit {
  const kind = readValAttr(node.child(C_NS, "splitType")) ?? "auto";
  const pos = readFloatVal(node.child(C_NS, "splitPos")) ?? 0;
  switch (kind) {
    case "pos":
      return { kind: "position", count: pos };
    case "val":
      return { kind: "value", threshold: pos };
    case "percent":
      return { kind: "percent", threshold: pos };
    case "cust": {
      const points =
        node.child(C_NS, "custSplit")?.children(C_NS, "secondPiePt") ?? [];
      const indices = points
        .map(readIntVal)
        .filter((i): i is number => i !== undefined && i >= 0 && i < count);
      return { kind: "custom", indices: [...new Set(indices)] };
    }
    default:
      return { kind: "auto" };
  }
}
export function readOfPieGroup(
  node: XmlElementCursor,
  style: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
) {
  const kind =
    readValAttr(node.child(C_NS, "ofPieType")) === "bar"
      ? "barOfPie"
      : "pieOfPie";
  const data = readCategoryGroup(node, style, ctx, kind);
  const first = data.series[0];
  const count = first?.categories.length ?? 0;
  const summaryNode = node
    .children(C_NS, "ser")[0]
    ?.children(C_NS, "dPt")
    .find((pt) => readIntVal(pt.child(C_NS, "idx")) === count);
  const noOutline =
    summaryNode
      ?.child(C_NS, "spPr")
      ?.child(A_NS, "ln")
      ?.child(A_NS, "noFill") !== undefined;
  return {
    ...data,
    noOutline,
    split: readSplit(node, count),
    secondPlotSize: readIntVal(node.child(C_NS, "secondPieSize")),
    gapWidth: readIntVal(node.child(C_NS, "gapWidth")),
    seriesLines: readAnalysisLine(node, "serLines", ctx) ?? false,
  };
}
export function buildOfPieGroup(
  group: ReturnType<typeof readOfPieGroup>,
  context: GroupImportAxes,
) {
  const { data, domain, normalizedSeries } = normalizeCategoryData(
    group,
    context,
  );
  const normalized = normalizeCircularLeaderLines(
    group.kind,
    normalizedSeries,
    group.dataLabels,
  );
  const first = normalized.series[0];
  // Office stores summary labels at N. They can enable leader lines even when
  // every source point has its labels switched off.
  const { [domain.length]: summary, ...points } = first?.points ?? {};
  const labels = summary?.dataLabels;
  const { text, ...settings } = labels || {};
  const ofPieAllowed = [
    "center",
    "insideEnd",
    "outsideEnd",
    "bestFit",
  ] as const;
  const groupDataLabels = narrowGroupDataLabels(
    normalized.dataLabels,
    ofPieAllowed,
  );
  const summaryLabels =
    labels === false
      ? false
      : Object.keys(settings).length > 0
        ? narrowGroupDataLabels(settings, ofPieAllowed)
        : undefined;
  return {
    kind: group.kind,
    data,
    series: first ? [{ ...first, points }] : [],
    split: group.split,
    secondPlotSize: group.secondPlotSize,
    gapWidth: group.gapWidth,
    seriesLines: group.seriesLines,
    varyColors: group.varyColors,
    ...(groupDataLabels === undefined ? {} : { dataLabels: groupDataLabels }),
    summarySlice:
      summary === undefined && !group.noOutline
        ? undefined
        : {
            fill: summary?.color,
            border: group.noOutline ? "none" : summary?.line,
            label: text,
            dataLabels:
              summaryLabels &&
              typeof summaryLabels === "object" &&
              Object.keys(summaryLabels).length === 0
                ? undefined
                : summaryLabels,
          },
  };
}
