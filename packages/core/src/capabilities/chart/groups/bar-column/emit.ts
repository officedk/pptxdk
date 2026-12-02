import type { ParsedColumnOrBarGroup } from "#chart/chart-model.ts";
import { grouping, type GroupEmitContext } from "../emit-context.ts";
import { type XmlElement, el } from "../../xml-tree.ts";

export function emitColumn(group: ParsedColumnOrBarGroup, { items, groupLabels }: GroupEmitContext): XmlElement {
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
        el("c:axId", { val: group.axes.category.id }), el("c:axId", { val: group.axes.value.id }),
      );
}
