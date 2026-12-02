import type { ParsedPieGroup, ParsedDoughnutGroup } from "#chart/chart-model.ts";
import { type GroupEmitContext } from "../emit-context.ts";
import { type XmlElement, el } from "../../xml-tree.ts";

export function emitPie(group: ParsedPieGroup | ParsedDoughnutGroup, { items, groupLabels }: GroupEmitContext): XmlElement {
      return el(
        group.kind === "pie" ? "c:pieChart" : "c:doughnutChart",
        null,
        el("c:varyColors", { val: group.varyColors ?? true }),
        items,
        groupLabels,
        el("c:firstSliceAng", { val: group.firstSliceAngle }),
        group.kind === "doughnut"
          ? el("c:holeSize", { val: group.holeSize })
          : undefined,
      );
}
