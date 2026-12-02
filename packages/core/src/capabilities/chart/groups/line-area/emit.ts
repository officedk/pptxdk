import type { ParsedAreaGroup, ParsedLineGroup } from "#chart/chart-model.ts";

import { analysisLine, upDownBars } from "../../native-analysis-lines.ts";
import { type XmlElement, el } from "../../xml-tree.ts";
import { grouping, type GroupEmitContext } from "../emit-context.ts";

function emitLine(
  group: ParsedLineGroup,
  { items, groupLabels, theme }: GroupEmitContext,
): XmlElement {
  return el(
    "c:lineChart",
    null,
    el("c:grouping", { val: grouping(group.stacking) }),
    group.varyColors === undefined
      ? undefined
      : el("c:varyColors", { val: group.varyColors }),
    items,
    groupLabels,
    analysisLine("dropLines", group.dropLines, theme),
    analysisLine("hiLowLines", group.hiLowLines, theme),
    upDownBars(group.upDownBars, theme),
    el("c:marker", { val: true }),
    el("c:axId", { val: group.axes.category.id }),
    el("c:axId", { val: group.axes.value.id }),
  );
}

function emitArea(
  group: ParsedAreaGroup,
  { items, groupLabels, theme }: GroupEmitContext,
): XmlElement {
  return el(
    "c:areaChart",
    null,
    el("c:grouping", { val: grouping(group.stacking) }),
    group.varyColors === undefined
      ? undefined
      : el("c:varyColors", { val: group.varyColors }),
    items,
    groupLabels,
    analysisLine("dropLines", group.dropLines, theme),
    el("c:axId", { val: group.axes.category.id }),
    el("c:axId", { val: group.axes.value.id }),
  );
}

export function emitLineArea(
  group: ParsedLineGroup | ParsedAreaGroup,
  context: GroupEmitContext,
): XmlElement {
  return group.kind === "line"
    ? emitLine(group, context)
    : emitArea(group, context);
}
