import type { ParsedColumnOrBarGroup } from "#chart/chart-model.ts";

import { analysisLine } from "../../native-analysis-lines.ts";
import { type XmlElement, el } from "../../xml-tree.ts";
import { grouping, type GroupEmitContext } from "../emit-context.ts";

export function emitColumn(
  group: ParsedColumnOrBarGroup,
  { items, groupLabels, theme }: GroupEmitContext,
): XmlElement {
  return el(
    "c:barChart",
    null,
    el("c:barDir", { val: group.kind === "bar" ? "bar" : "col" }),
    el("c:grouping", { val: grouping(group.stacking) }),
    group.varyColors === undefined
      ? undefined
      : el("c:varyColors", { val: group.varyColors }),
    items,
    groupLabels,
    el("c:gapWidth", { val: Math.round(group.gapWidth) }),
    group.overlap !== undefined
      ? el("c:overlap", { val: Math.round(group.overlap) })
      : group.stacking === "clustered"
        ? undefined
        : el("c:overlap", { val: 100 }),
    analysisLine("serLines", group.seriesLines, theme),
    el("c:axId", { val: group.axes.category.id }),
    el("c:axId", { val: group.axes.value.id }),
  );
}
