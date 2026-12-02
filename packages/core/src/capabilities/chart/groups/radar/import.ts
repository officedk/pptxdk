import { C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import {
  readCategoryGroup,
  normalizeCategoryData,
  categoryAxes,
} from "../../chart-import-category.ts";
import {
  type ChartImportContext,
  type NativeChartTextStyle,
  type GroupImportAxes,
  narrowGroupDataLabels,
} from "../../chart-import-fields.ts";

export function readRadarGroup(
  group: XmlElementCursor,
  style: NativeChartTextStyle | undefined,
  ctx: ChartImportContext,
) {
  const radarStyle = group.child(C_NS, "radarStyle")?.attrsObject(["val"]).val;
  return {
    ...readCategoryGroup(
      group,
      style,
      ctx,
      "radar",
      undefined,
      radarStyle === "filled",
    ),
    radarStyle,
  };
}

export function buildRadarGroup(
  group: ReturnType<typeof readRadarGroup>,
  ctx: GroupImportAxes,
) {
  const { domain, normalizedSeries } = normalizeCategoryData(group, ctx);
  return {
    kind: "radar",
    axes: categoryAxes(group, ctx),
    data: { kind: "shared-categories", categories: domain },
    series: normalizedSeries,
    ...(group.radarStyle === "filled"
      ? { filled: true }
      : group.radarStyle === "marker"
        ? { markers: true }
        : {}),
    ...(group.varyColors === undefined ? {} : { varyColors: group.varyColors }),
    ...(group.dataLabels === undefined
      ? {}
      : { dataLabels: narrowGroupDataLabels(group.dataLabels, []) }),
  };
}
