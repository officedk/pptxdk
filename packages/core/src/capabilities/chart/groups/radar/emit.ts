import type { ParsedRadarGroup } from "../../chart-model.ts";
import { el } from "../../xml-tree.ts";
import type { GroupEmitContext } from "../emit-context.ts";

export function emitRadar(
  group: ParsedRadarGroup,
  { items, groupLabels }: GroupEmitContext,
) {
  return el(
    "c:radarChart",
    null,
    el("c:radarStyle", {
      val: group.filled ? "filled" : group.markers ? "marker" : "standard",
    }),
    group.varyColors === undefined
      ? undefined
      : el("c:varyColors", { val: group.varyColors }),
    items,
    groupLabels,
    el("c:axId", { val: group.axes.category.id }),
    el("c:axId", { val: group.axes.value.id }),
  );
}
