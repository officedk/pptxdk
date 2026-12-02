import { C_NS, XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  readStacking,
  readCategoryGroup,
  normalizeCategoryData,
  categoryAxes,
} from "../../chart-import-category.ts";
import {
  consumeSubtree,
  type ChartImportContext,
  type NativeChartTextStyle,
  narrowGroupDataLabels,
  type GroupImportAxes,
} from "../../chart-import-fields.ts";
import { type ChartDataLabels } from "../../chart-schemas.ts";

export function readLineAreaGroup(
  groupCursor: XmlElementCursor,
  inheritedChartStyle: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
) {
  const kind = groupCursor.localName === "lineChart" ? "line" : "area";
  const stacking = readStacking(groupCursor);
  if (kind === "line") {
    const markerEl = groupCursor.child(C_NS, "marker");
    if (markerEl !== undefined) consumeSubtree(markerEl);
    const smoothEl = groupCursor.child(C_NS, "smooth");
    if (smoothEl !== undefined) consumeSubtree(smoothEl);
  }
  return {
    ...readCategoryGroup(groupCursor, inheritedChartStyle, ctx, kind, stacking),
    stacking,
  };
}
export function buildLineAreaGroup(
  group: ReturnType<typeof readLineAreaGroup>,
  context: GroupImportAxes,
) {
  const { domain, normalizedSeries } = normalizeCategoryData(group, context);
  const axesRef = categoryAxes(group, context);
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
    ...(group.varyColors === undefined ? {} : { varyColors: group.varyColors }),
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
}
