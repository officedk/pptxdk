import { CapabilityError } from "#/kernel/capability.ts";

import { supportsBlankValues } from "./blank-values.ts";
import { parsedAxes } from "./chart-axes.ts";
import type { ParsedChartGroup } from "./chart-model.ts";
import { supportsDataTable, chartDataTableSchema } from "./chart-schemas.ts";
import {
  parseChartGroupBySchema,
  parseChartDisplayBlanksAsBySchema,
} from "./chart-schemas.ts";
import type { ChartGroup } from "./chart-types.ts";
import { resolveBarColumn } from "./groups/bar-column/resolve.ts";
import { resolveBubble } from "./groups/bubble/resolve.ts";
import { visitChartGroup, type FamilyHandlers } from "./groups/families.ts";
import { resolveLineArea } from "./groups/line-area/resolve.ts";
import { resolveOfPie } from "./groups/of-pie/resolve.ts";
import { resolveCircular } from "./groups/pie-doughnut/resolve.ts";
import { resolveRadar } from "./groups/radar/resolve.ts";
import type { GroupResolveContext } from "./groups/resolve-context.ts";
import { resolveScatter } from "./groups/scatter/resolve.ts";
import { resolveStock } from "./groups/stock/resolve.ts";

const groupResolvers: FamilyHandlers<
  ChartGroup,
  GroupResolveContext,
  ParsedChartGroup
> = {
  "bar-column": resolveBarColumn,
  "line-area": resolveLineArea,
  "of-pie": resolveOfPie,
  "pie-doughnut": resolveCircular,
  stock: resolveStock,
  radar: resolveRadar,
  bubble: resolveBubble,
  scatter: resolveScatter,
};

/** Resolve group ownership, shared domains, axis bindings and the native series order together. */
export function resolveChartTopology(props: Readonly<Record<string, unknown>>) {
  const rawGroups = props["groups"];
  if (!Array.isArray(rawGroups) || rawGroups.length === 0)
    throw new CapabilityError(
      "invalid-chart-groups",
      "Chart.groups must contain at least one group",
      undefined,
      { field: "groups" },
    );
  const drafts = rawGroups.map((group, index) =>
    parseChartGroupBySchema(group, `groups.${index}`),
  );
  const { axes, groupAxes } = parsedAxes(props["axes"], drafts);
  const categoryDomains = new Map<string, readonly string[]>();
  for (const [groupIndex, draft] of drafts.entries()) {
    if (draft.kind === "scatter" || draft.kind === "bubble") continue;
    if (draft.data.kind === "independent-categories") continue;
    const resolved = groupAxes[groupIndex];
    if (resolved === undefined || resolved.kind !== "category") continue;
    const domain =
      draft.data.kind === "date-categories"
        ? draft.data.dates
        : draft.data.categories;
    const existing = categoryDomains.get(resolved.category.name);
    if (existing === undefined) {
      categoryDomains.set(resolved.category.name, domain);
      continue;
    }
    if (
      existing.length !== domain.length ||
      existing.some((category, index) => category !== domain[index])
    ) {
      throw new CapabilityError(
        "chart-category-domain-mismatch",
        `Chart groups sharing category axis "${resolved.category.name}" must have the same ordered category domain`,
        undefined,
        { field: `groups.${groupIndex}.data.categories` },
      );
    }
  }

  const blanks = parseChartDisplayBlanksAsBySchema(props["displayBlanksAs"]);
  if (blanks !== undefined && !supportsBlankValues(drafts, blanks))
    throw new CapabilityError(
      "invalid-chart-missing-values",
      `The chart groups do not support displayBlanksAs "${blanks}"`,
      undefined,
      { field: "displayBlanksAs" },
    );
  let firstSeriesIndex = 0;
  const groups = drafts.map((group, groupIndex) => {
    const context = {
      groupIndex,
      firstSeriesIndex,
      axes: groupAxes[groupIndex],
    };
    const resolved = visitChartGroup(group, context, groupResolvers);
    firstSeriesIndex += resolved.series.length;
    return resolved;
  });
  const table = chartDataTableSchema.optional().safeParse(props["dataTable"]);
  if (
    !table.success ||
    (table.data !== undefined && !supportsDataTable(groups))
  ) {
    throw new CapabilityError(
      "invalid-chart-option",
      "Chart.dataTable requires a valid table on vertical category groups",
      undefined,
      { field: "dataTable" },
    );
  }
  const dataTable = table.data === true ? {} : table.data || undefined;
  return { axes, groups, blanks, dataTable };
}
