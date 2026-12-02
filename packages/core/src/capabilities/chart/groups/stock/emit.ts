import type { ParsedStockGroup } from "../../chart-model.ts";
import { analysisLine, upDownBars } from "../../native-analysis-lines.ts";
import { el } from "../../xml-tree.ts";
import type { GroupEmitContext } from "../emit-context.ts";

export function emitStock(
  group: ParsedStockGroup,
  { items, groupLabels, theme }: GroupEmitContext,
) {
  return el(
    "c:stockChart",
    null,
    items,
    groupLabels,
    analysisLine("dropLines", group.dropLines, theme),
    analysisLine("hiLowLines", group.hiLowLines, theme),
    upDownBars(group.upDownBars, theme),
    el("c:axId", { val: group.axes.category.id }),
    el("c:axId", { val: group.axes.value.id }),
  );
}
