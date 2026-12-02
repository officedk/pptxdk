import type {
  ParsedChart,
  ParsedChartSeries,
  ParsedCategoryAxis,
} from "./chart-model.ts";
import { calendarDay, dateTickLabel, defaultDateFormat } from "./date-axis.ts";

/** Native table rows follow the workbook series order, independently of visible legend entries. */
export function dataTableRows(parsed: ParsedChart) {
  const rows: {
    series: ParsedChartSeries;
    axis: ParsedCategoryAxis;
    headers: readonly string[];
  }[] = [];
  for (const group of parsed.groups) {
    if (
      group.kind !== "column" &&
      group.kind !== "line" &&
      group.kind !== "area" &&
      group.kind !== "stock"
    )
      continue;
    const axis = group.axes.category;
    const spec = axis.spec;
    const headers =
      spec.kind === "date"
        ? group.data.categories.map((date) =>
            dateTickLabel(
              calendarDay(date),
              spec.numberFormat ?? defaultDateFormat,
            ),
          )
        : group.data.categories;
    for (const series of group.series) rows.push({ series, axis, headers });
  }
  return rows;
}
