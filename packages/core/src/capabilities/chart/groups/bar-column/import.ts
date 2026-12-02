import { z } from "zod";

import { C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  readStacking,
  readCategoryGroup,
  normalizeCategoryData,
  categoryAxes,
} from "../../chart-import-category.ts";
import {
  readIntVal,
  type ChartImportContext,
  type NativeChartTextStyle,
  narrowGroupDataLabels,
  type GroupImportAxes,
} from "../../chart-import-fields.ts";
import { readAnalysisLine } from "../../native-analysis-lines.ts";

const BarDirSchema = z.object({ val: z.enum(["col", "bar"]) });
export function readBarColumnGroup(
  groupCursor: XmlElementCursor,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
) {
  const barDirCursor = groupCursor.child(C_NS, "barDir");
  const parsedDir = BarDirSchema.safeParse(
    barDirCursor?.attrsObject(["val"]) ?? {},
  );
  const kind =
    parsedDir.success && parsedDir.data.val === "bar" ? "bar" : "column";
  const stacking = readStacking(groupCursor);
  const data = readCategoryGroup(
    groupCursor,
    inheritedChartStyle,
    ctx,
    kind,
    stacking,
  );
  let gapWidth: number | undefined;
  let overlap: number | undefined;
  const gw = readIntVal(groupCursor.child(C_NS, "gapWidth"));
  if (gw !== undefined && gw >= 0 && gw <= 500) gapWidth = gw;
  const ov = readIntVal(groupCursor.child(C_NS, "overlap"));
  if (ov !== undefined && ov >= -100 && ov <= 100) overlap = ov;
  return {
    ...data,
    stacking,
    gapWidth,
    overlap,
    seriesLines:
      stacking === undefined
        ? undefined
        : readAnalysisLine(groupCursor, "serLines", ctx),
  };
}

export function buildBarColumnGroup(
  group: ReturnType<typeof readBarColumnGroup>,
  context: GroupImportAxes,
) {
  const { data, normalizedSeries } = normalizeCategoryData(group, context);
  const axesRef = categoryAxes(group, context);
  const commonColBar = {
    ...(group.varyColors === undefined ? {} : { varyColors: group.varyColors }),
    kind: group.kind,
    data,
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
      seriesLines: group.seriesLines,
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
    ...(unstackedLabels === undefined ? {} : { dataLabels: unstackedLabels }),
  };
}
