import type { ParsedOfPieGroup } from "../../chart-model.ts";
import { analysisLine } from "../../native-analysis-lines.ts";
import { el } from "../../xml-tree.ts";
import type { GroupEmitContext } from "../emit-context.ts";

export function emitOfPie(
  group: ParsedOfPieGroup,
  { items, groupLabels, theme }: GroupEmitContext,
) {
  const { split } = group;
  return el(
    "c:ofPieChart",
    null,
    el("c:ofPieType", { val: group.kind === "pieOfPie" ? "pie" : "bar" }),
    el("c:varyColors", { val: group.varyColors ?? true }),
    items,
    groupLabels,
    el("c:gapWidth", { val: group.gapWidth }),
    // Office writes no c:splitType for an automatic split, and the explicit
    // "auto" enumeration is not supported by PowerPoint. Omit the element and
    // keep the automatic split semantics.
    split.kind === "auto"
      ? undefined
      : el("c:splitType", {
          val: (
            {
              position: "pos",
              value: "val",
              percent: "percent",
              custom: "cust",
            } as const
          )[split.kind],
        }),
    split.kind === "position" ||
      split.kind === "percent" ||
      split.kind === "value"
      ? el("c:splitPos", {
          val: split.kind === "position" ? split.count : split.threshold,
        })
      : undefined,
    split.kind === "custom"
      ? el(
          "c:custSplit",
          null,
          split.indices.map((val) => el("c:secondPiePt", { val })),
        )
      : undefined,
    el("c:secondPieSize", { val: group.secondPlotSize }),
    analysisLine("serLines", group.seriesLines, theme),
  );
}
