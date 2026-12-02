import type { Rect, PaintContext } from "#/kernel/capability.ts";

import { textOnlyChartStyle, type ParsedChart } from "../chart-model.ts";
import type { ChartDataTable } from "../chart-types.ts";
import { dataTableRows } from "../data-table.ts";
import { collectSeriesKeys, renderLegendIconSvg } from "./legend.ts";
import {
  resolveChartLineStroke,
  strokeAttrs,
  type ChartFillPainter,
} from "./style.ts";
import {
  mergeChartTextStyle,
  renderChartTextSvg,
  type ChartTextClipAllocator,
} from "./text-render.ts";
import type { AxisScale, CategoryAxisScale } from "./types.ts";

/** Split at midpoints between observations, including reversed and irregular calendar domains. */
function tableColumns(scale: CategoryAxisScale, count: number, plot: Rect) {
  const points = Array.from({ length: count }, (_, index) => ({
    index,
    center: scale.indexToScreen(index, plot),
  }))
    .filter((p) => p.center >= plot.x && p.center <= plot.x + plot.width)
    .sort((a, b) => a.center - b.center);
  const columns: { index: number; x: number; width: number }[] = [];
  for (let start = 0; start < points.length;) {
    const point = points[start]!;
    let end = start + 1;
    while (end < points.length && points[end]!.center === point.center) end++;
    const left =
      start === 0 ? plot.x : (point.center + points[start - 1]!.center) / 2;
    const right =
      end === points.length
        ? plot.x + plot.width
        : (point.center + points[end]!.center) / 2;
    const width = (right - left) / (end - start);
    for (let k = start; k < end; k++)
      columns.push({
        index: points[k]!.index,
        x: left + (k - start) * width,
        width,
      });
    start = end;
  }
  return columns;
}

export function renderDataTable(
  parsed: ParsedChart,
  table: ChartDataTable,
  box: Rect,
  plot: Rect,
  scales: ReadonlyMap<string, AxisScale>,
  context: PaintContext,
  paintFill: ChartFillPainter,
  clipAllocator: ChartTextClipAllocator,
): string {
  if (box.height <= 0) return "";
  const rows = dataTableRows(parsed);
  const style = mergeChartTextStyle(
    textOnlyChartStyle(parsed.style),
    table.style,
  );
  const keys =
    table.showKeys === false ? [] : collectSeriesKeys(parsed, context.theme);
  const stroke = resolveChartLineStroke(table.line, context.theme, {
    color: "tx1",
    width: 1,
  })!;
  const rowHeight = box.height / (rows.length + 1);
  const parts: string[] = [];
  const segments: string[] = [];
  function write(text: string, cell: Rect, align: "left" | "center") {
    if (cell.width > 0)
      parts.push(
        renderChartTextSvg({
          text,
          box: cell,
          style,
          theme: context.theme,
          slideNumber: context.slideNumber,
          labelPath: "Chart.dataTable.style",
          align,
          clipBox: cell,
          clipAllocator,
        }),
      );
  }
  function band(
    y: number,
    axisName: string,
    values: readonly (string | number | null)[],
  ) {
    const scale = scales.get(axisName);
    if (scale?.kind !== "category") return;
    const columns = tableColumns(scale, values.length, plot);
    for (const { index, x, width } of columns) {
      const cell = { x, y, width, height: rowHeight };
      write(String(values[index] ?? ""), cell, "center");
      if (table.showVertBorder !== false && x > box.x)
        segments.push(`M${x} ${y}v${rowHeight}`);
    }
  }
  const header = rows.reduce<(typeof rows)[number] | undefined>(
    (best, row) =>
      !best || row.headers.length > best.headers.length ? row : best,
    undefined,
  );
  if (header) band(box.y, header.axis.name, header.headers);
  for (const [index, row] of rows.entries()) {
    const y = box.y + (index + 1) * rowHeight;
    if (table.showHorzBorder !== false)
      segments.push(`M${box.x} ${y}h${box.width}`);
    const nameWidth = Math.max(0, plot.x - box.x);
    const key = keys[row.series.seriesIndex];
    const iconWidth = key ? Math.min(rowHeight, nameWidth / 2) : 0;
    if (key && iconWidth > 0)
      parts.push(
        renderLegendIconSvg(
          key,
          box.x,
          y,
          { rowHeight, swatchSize: iconWidth * 0.7, iconWidth },
          paintFill,
        ),
      );
    write(
      row.series.name,
      {
        x: box.x + iconWidth + 2,
        y,
        width: nameWidth - iconWidth - 3,
        height: rowHeight,
      },
      "left",
    );
    band(y, row.axis.name, row.series.values);
  }
  if (table.showOutline !== false)
    segments.push(
      `M${box.x} ${box.y}h${box.width}v${box.height}h-${box.width}Z`,
    );
  if (segments.length)
    parts.push(
      `<path d="${segments.join(" ")}" ${strokeAttrs(stroke)} fill="none"/>`,
    );
  return parts.join("");
}
