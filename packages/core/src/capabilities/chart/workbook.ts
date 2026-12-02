import { strToU8, zipSync } from "fflate";

import { namespaces } from "#/kernel/pptx-write/xml.ts";
import { isCircularGroup } from "#chart/circular-kind.ts";

import { nativeBlankDisplay } from "./blank-values.ts";
import { mergeDataLabels } from "./chart-labels.ts";
import type {
  ParsedChart,
  ParsedChartGroup,
  ParsedChartSeries,
} from "./chart-model.ts";
import type { ChartDataLabelSettings, ChartErrorBars } from "./chart-types.ts";
import { excelDateSerial, defaultDateFormat } from "./date-axis.ts";
import { type XmlElement, el, serialize } from "./xml-tree.ts";

export const sheet = "Sheet1";

export function columnName(index: number): string {
  let name = "";
  for (let rest = index + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) {
    name = String.fromCharCode(65 + ((rest - 1) % 26)) + name;
  }
  return name;
}

export type ChartSeriesCells = {
  readonly nameColumn: number;
  readonly category?: {
    readonly column: number;
    readonly pointCount: number;
  };
  readonly value?: {
    readonly column: number;
    /** Keep a closed market day off the plot when other groups must display blanks as zero. */
    readonly missingValue?: "#N/A";
  };
  readonly x?: {
    readonly column: number;
    readonly pointCount: number;
    readonly labelFormats: ScatterXLabelFormats;
  };
  readonly size?: {
    readonly column: number;
    readonly pointCount: number;
    readonly plottedColumn?: number;
  };
  readonly y?: {
    readonly column: number;
    readonly pointCount: number;
  };
};

export type ScatterXLabelFormats = {
  readonly baseFormatCode: string;
  readonly pointFormatCodes: readonly string[];
};

export type ChartCells = {
  readonly categoryColumns: ReadonlyMap<
    string,
    { readonly column: number; readonly categories: readonly string[] }
  >;
  readonly axislessCategoryColumns: ReadonlyMap<
    number,
    { readonly column: number; readonly categories: readonly string[] }
  >;
  readonly independentCategoryColumns: ReadonlyMap<
    number,
    { readonly column: number; readonly categories: readonly string[] }
  >;
  readonly series: ReadonlyMap<number, ChartSeriesCells>;
  readonly projectedScatterXAxes: ReadonlySet<number>;
  readonly displayBlanksAs: ParsedChart["displayBlanksAs"];
  readonly plottedSizeColumns: readonly number[];
  readonly nextColumn: number;
};

function scatterXFormatCode(
  labels: false | ChartDataLabelSettings | undefined,
): string {
  return labels !== undefined && labels !== false && labels.xValue === true
    ? (labels.numberFormat ?? "General")
    : "General";
}

/**
 * Assigns workbook columns and scatter X label formats for every parsed series once.
 *
 * Category axes own the leading columns because several groups may share one ordered domain;
 * each remaining category series owns one value column, and every scatter series owns its own
 * X and Y columns. The chart cache, embedded workbook, and affected default X axis read this
 * mapping so their coordinate formats stay aligned.
 */
export function chartCells(parsed: ParsedChart): ChartCells {
  const categoryColumns = new Map<
    string,
    { column: number; categories: readonly string[] }
  >();
  const axislessCategoryColumns = new Map<
    number,
    { column: number; categories: readonly string[] }
  >();
  const independentCategoryColumns = new Map<
    number,
    { column: number; categories: readonly string[] }
  >();
  let nextColumn = 0;
  for (const [groupIndex, group] of parsed.groups.entries()) {
    if (group.kind === "scatter" || group.kind === "bubble") continue;
    if (group.data.kind === "independent-categories") continue;
    if (isCircularGroup(group)) {
      // Pie and doughnut groups have no axis identity; only one group may exist.
      axislessCategoryColumns.set(groupIndex, {
        column: nextColumn,
        categories: group.data.categories,
      });
      nextColumn += 1;
      continue;
    }
    const name = group.axes.category.name;
    if (categoryColumns.has(name)) continue;
    categoryColumns.set(name, {
      column: nextColumn,
      categories: group.data.categories,
    });
    nextColumn += 1;
  }
  if (
    categoryColumns.size === 0 &&
    axislessCategoryColumns.size === 0 &&
    parsed.groups.some(
      (group) => group.kind === "scatter" || group.kind === "bubble",
    )
  ) {
    // Preserve the established scatter workbook layout: column A stays blank and the first
    // series starts in B. Mixed charts begin series columns after their category columns.
    nextColumn = 1;
  }
  const displayBlanksAs = nativeBlankDisplay(parsed);
  const series = new Map<number, ChartSeriesCells>();
  const projectedScatterXAxes = new Set<number>();
  for (const [groupIndex, group] of parsed.groups.entries()) {
    if (group.kind === "scatter" || group.kind === "bubble") {
      for (const item of group.series) {
        const seriesLabels = mergeDataLabels(group.dataLabels, item.dataLabels);
        const pointBase = seriesLabels === false ? {} : seriesLabels;
        const labelFormats: ScatterXLabelFormats = {
          baseFormatCode: scatterXFormatCode(seriesLabels),
          pointFormatCodes: item.x.map((value, index) => {
            const pointLabels = mergeDataLabels(
              pointBase,
              item.points?.[index]?.dataLabels,
            );
            const formatCode = scatterXFormatCode(pointLabels);
            if (
              value !== null &&
              value !== undefined &&
              formatCode !== "General"
            ) {
              projectedScatterXAxes.add(group.axes.x.id);
            }
            return formatCode;
          }),
        };
        series.set(item.seriesIndex, {
          nameColumn: nextColumn,
          x: {
            column: nextColumn,
            pointCount: item.x.length,
            labelFormats,
          },
          y: { column: nextColumn + 1, pointCount: item.y.length },
          ...("size" in item
            ? { size: { column: nextColumn + 2, pointCount: item.size.length } }
            : {}),
        });
        nextColumn += "size" in item ? 3 : 2;
      }
      continue;
    }
    if (group.data.kind === "independent-categories") {
      for (const item of group.series) {
        const categoryColumn = nextColumn;
        const valueColumn = nextColumn + 1;
        independentCategoryColumns.set(item.seriesIndex, {
          column: categoryColumn,
          categories: item.categories,
        });
        series.set(item.seriesIndex, {
          nameColumn: valueColumn,
          category: {
            column: categoryColumn,
            pointCount: item.categories.length,
          },
          value: { column: valueColumn },
        });
        nextColumn += 2;
      }
      continue;
    }
    const category = isCircularGroup(group)
      ? axislessCategoryColumns.get(groupIndex)
      : categoryColumns.get(group.axes.category.name);
    if (category === undefined) {
      throw new Error(
        "Category chart group is missing its workbook category column",
      );
    }
    for (const item of group.series) {
      series.set(item.seriesIndex, {
        nameColumn: nextColumn,
        category: {
          column: category.column,
          pointCount: group.data.categories.length,
        },
        value: {
          column: nextColumn,
          ...(group.kind === "stock" && displayBlanksAs === "zero"
            ? { missingValue: "#N/A" as const }
            : {}),
        },
      });
      nextColumn += 1;
    }
  }
  // Append formula columns after all editable inputs so the series keep their original columns.
  const plottedSizeColumns: number[] = [];
  if (displayBlanksAs === "zero") {
    for (const [index, item] of series) {
      if (item.size === undefined || item.size.pointCount === 0) continue;
      plottedSizeColumns.push(nextColumn);
      series.set(index, {
        ...item,
        size: { ...item.size, plottedColumn: nextColumn++ },
      });
    }
  }
  return {
    categoryColumns,
    axislessCategoryColumns,
    independentCategoryColumns,
    series,
    projectedScatterXAxes,
    displayBlanksAs,
    plottedSizeColumns,
    nextColumn,
  };
}

/** The hidden size range follows edits to any of the three author-facing inputs. */
export function plottedBubbleSizeFormula(
  x: string,
  size: string,
  row: number,
): string {
  return `IF(COUNT(${x}${row}:${size}${row})=3,${size}${row},NA())`;
}

export function rangeFormula(column: number, pointCount: number): string {
  const name = columnName(column);
  return `${sheet}!$${name}$2:$${name}$${pointCount + 1}`;
}

export type ErrorBarDirection = "value" | "x" | "y";

export type ErrorBarChannel = {
  readonly seriesIndex: number;
  /** Author-facing series axis; category custom channels always use value. */
  readonly channelDirection: ErrorBarDirection;
  readonly side: "plus" | "minus";
  readonly column: number;
  readonly pointCount: number;
  readonly values: readonly (number | null)[];
  readonly header: string;
};

export type ErrorBarChannelMap = ReadonlyMap<string, ErrorBarChannel>;

export function errorBarChannelKey(
  seriesIndex: number,
  channelDirection: ErrorBarDirection,
  side: "plus" | "minus",
): string {
  return `${seriesIndex}:${channelDirection}:${side}`;
}

/**
 * Allocates one workbook column per declared custom error-bar side after the unique
 * `chartCells()` data columns. Those columns can include multiple category and XY ranges,
 * so this function appends after `cells.nextColumn` instead of assuming a single A column.
 * Both the chart writer and the workbook writer consume this mapping so a formula and its
 * cells cannot drift apart. A category custom series always has the channel identity `value`;
 * the writer decides separately whether the native element stores x or y errDir. Null magnitudes
 * keep their original slot through numRef indices.
 */
export function errorBarChannels(
  parsed: ParsedChart,
  startColumn: number,
): ErrorBarChannelMap {
  let nextColumn = startColumn;
  const channels = new Map<string, ErrorBarChannel>();
  const add = (
    seriesIndex: number,
    seriesName: string,
    channelDirection: ErrorBarDirection,
    bars: ChartErrorBars | undefined,
    pointCount: number,
    axisLabel: string,
  ): void => {
    if (bars === undefined || bars.type !== "custom") return;
    for (const side of ["plus", "minus"] as const) {
      const values = bars[side];
      if (values === undefined) continue;
      const header = `${seriesName}${axisLabel === "" ? "" : ` ${axisLabel}`} ${side === "plus" ? "+" : "-"}`;
      channels.set(errorBarChannelKey(seriesIndex, channelDirection, side), {
        seriesIndex,
        channelDirection,
        side,
        column: nextColumn,
        pointCount,
        values,
        header,
      });
      nextColumn += 1;
    }
  };
  for (const series of parsed.series) {
    if (series.errorBars === undefined) continue;
    if ("x" in series) {
      add(
        series.seriesIndex,
        series.name,
        "x",
        series.errorBars.x,
        series.x.length,
        "X",
      );
      add(
        series.seriesIndex,
        series.name,
        "y",
        series.errorBars.y,
        series.y.length,
        "Y",
      );
    } else {
      add(
        series.seriesIndex,
        series.name,
        "value",
        series.errorBars,
        series.values.length,
        "",
      );
    }
  }
  return channels;
}

export function errorBarFormula(channel: ErrorBarChannel): string {
  const column = columnName(channel.column - 1);
  return `${sheet}!$${column}$2:$${column}$${channel.pointCount + 1}`;
}

export type SeriesCells = {
  /** Zero-based worksheet category column, matching columnName. */
  readonly categoryColumn: number;
  /** Zero-based worksheet value column; also holds the series name in row 1. */
  readonly valueColumn: number;
  readonly rows: number;
};

/** Maps an independent-ring series to its columns for c15 label-range detection. */
export function seriesCells(
  group: ParsedChartGroup,
  series: ParsedChartSeries,
): SeriesCells {
  if (
    group.kind !== "scatter" &&
    group.kind !== "bubble" &&
    group.data.kind === "independent-categories"
  ) {
    return {
      categoryColumn: series.seriesIndex * 2,
      valueColumn: series.seriesIndex * 2 + 1,
      rows: series.categories.length,
    };
  }
  return {
    categoryColumn: 0,
    valueColumn: series.seriesIndex + 1,
    rows: series.categories.length,
  };
}

function inlineString(reference: string, value: string): XmlElement {
  return el(
    "c",
    { r: reference, t: "inlineStr" },
    el("is", null, el("t", null, value)),
  );
}

/** Excel requires cells in column order to activate the embedded chart workbook.
 * Within one row every reference has the same row suffix, and Z precedes AA. */
function worksheetRow(row: number, cells: XmlElement[]): XmlElement {
  cells.sort((left, right) => {
    const a = String(left.attributes["r"]);
    const b = String(right.attributes["r"]);
    return a.length - b.length || a.localeCompare(b, "en");
  });
  return el("row", { r: row }, cells);
}

export function chartWorkbook(parsed: ParsedChart): Uint8Array {
  const spreadsheet =
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const officeRelationships = namespaces.r;
  const cells = chartCells(parsed);
  const channels = [...errorBarChannels(parsed, cells.nextColumn + 1).values()];
  const dateFormats = new Map<number, string>();
  for (const axis of parsed.axes) {
    if (axis.spec.kind !== "date") continue;
    const column = cells.categoryColumns.get(axis.name)?.column;
    if (column !== undefined)
      dateFormats.set(column, axis.spec.numberFormat ?? defaultDateFormat);
  }
  const numberFormats = [
    ...new Set([
      ...dateFormats.values(),
      ...[...cells.series.values()].flatMap(
        (item) => item.x?.labelFormats.pointFormatCodes ?? [],
      ),
    ]),
  ].filter((formatCode) => formatCode !== "General");
  const numberFormatIds = new Map(
    numberFormats.map((formatCode, index) => [formatCode, 164 + index]),
  );
  const numberFormatStyleIndices = new Map(
    numberFormats.map((formatCode, index) => [formatCode, index + 1]),
  );
  const independent =
    parsed.groups.length === 1 &&
    parsed.groups[0]!.kind === "doughnut" &&
    parsed.groups[0]!.data.kind === "independent-categories";
  const headerCells: XmlElement[] = [inlineString("A1", " ")];
  if (independent) {
    for (const item of parsed.series as readonly ParsedChartSeries[]) {
      const itemCells = cells.series.get(item.seriesIndex);
      if (itemCells?.value === undefined) {
        throw new Error(
          `Chart series ${item.seriesIndex} is missing workbook columns`,
        );
      }
      headerCells.push(
        inlineString(`${columnName(itemCells.value.column)}1`, item.name),
      );
    }
  } else {
    for (const { column } of [
      ...cells.categoryColumns.values(),
      ...cells.axislessCategoryColumns.values(),
    ]) {
      if (column !== 0) {
        headerCells.push(inlineString(`${columnName(column)}1`, " "));
      }
    }
    for (const group of parsed.groups) {
      for (const series of group.series) {
        const item = cells.series.get(series.seriesIndex);
        if (item === undefined) {
          throw new Error(
            `Chart series ${series.seriesIndex} is missing workbook columns`,
          );
        }
        headerCells.push(
          inlineString(`${columnName(item.nameColumn)}1`, series.name),
        );
        if (item.size !== undefined)
          headerCells.push(
            inlineString(`${columnName(item.size.column)}1`, "Size"),
          );
        if (item.y !== undefined) {
          headerCells.push(inlineString(`${columnName(item.y.column)}1`, "Y"));
        }
      }
    }
  }
  for (const column of cells.plottedSizeColumns) {
    headerCells.push(inlineString(`${columnName(column)}1`, "Plotted size"));
  }
  for (const channel of channels) {
    headerCells.push(
      inlineString(`${columnName(channel.column - 1)}1`, channel.header),
    );
  }
  const header = worksheetRow(1, headerCells);
  let rowXml: XmlElement[];
  if (independent) {
    const rows: XmlElement[][] = [];
    const series = parsed.series as readonly ParsedChartSeries[];
    const rowCount = Math.max(
      0,
      ...series.map((item) => item.categories.length),
    );
    for (let row = 0; row < rowCount; row += 1) rows.push([]);
    for (const item of series) {
      const itemCells = cells.series.get(item.seriesIndex);
      if (itemCells?.category === undefined || itemCells.value === undefined) {
        throw new Error(
          `Chart series ${item.seriesIndex} is missing workbook columns`,
        );
      }
      for (const [row, category] of item.categories.entries()) {
        rows[row]!.push(
          inlineString(
            `${columnName(itemCells.category.column)}${row + 2}`,
            category,
          ),
        );
        const value = item.values[row];
        if (value !== null && value !== undefined) {
          rows[row]!.push(
            el(
              "c",
              { r: `${columnName(itemCells.value.column)}${row + 2}` },
              el("v", null, String(value)),
            ),
          );
        }
      }
    }
    rowXml = rows.map((items, index) => worksheetRow(index + 2, items));
  } else {
    const rows = new Map<number, XmlElement[]>();
    const addCell = (row: number, cell: XmlElement | undefined) => {
      if (cell === undefined) return;
      const items = rows.get(row);
      if (items === undefined) rows.set(row, [cell]);
      else items.push(cell);
    };
    const categoryRanges = [
      ...cells.categoryColumns.values(),
      ...cells.axislessCategoryColumns.values(),
    ];
    for (const { column, categories } of categoryRanges) {
      for (const [index, category] of categories.entries()) {
        const row = index + 2;
        const reference = `${columnName(column)}${row}`;
        const format = dateFormats.get(column);
        addCell(
          row,
          format === undefined
            ? inlineString(reference, category)
            : el(
                "c",
                { r: reference, s: numberFormatStyleIndices.get(format) },
                el("v", null, String(excelDateSerial(category))),
              ),
        );
      }
    }
    for (const group of parsed.groups) {
      for (const series of group.series) {
        const item = cells.series.get(series.seriesIndex);
        if (item === undefined) continue;
        if ("x" in series) {
          const scatter = series;
          for (let index = 0; index < scatter.x.length; index += 1) {
            const row = index + 2;
            const x = scatter.x[index];
            const y = scatter.y[index];
            const size = "size" in series ? series.size[index] : undefined;
            if (size !== undefined && size !== null && item.size !== undefined)
              addCell(
                row,
                el(
                  "c",
                  { r: `${columnName(item.size.column)}${row}` },
                  el("v", null, String(size)),
                ),
              );

            if (
              item.size?.plottedColumn !== undefined &&
              item.x !== undefined
            ) {
              const plotted =
                x == null || y == null || size == null ? "#N/A" : size;
              addCell(
                row,
                el(
                  "c",
                  {
                    r: `${columnName(item.size.plottedColumn)}${row}`,
                    t: plotted === "#N/A" ? "e" : undefined,
                  },
                  el(
                    "f",
                    null,
                    plottedBubbleSizeFormula(
                      columnName(item.x.column),
                      columnName(item.size.column),
                      row,
                    ),
                  ),
                  el("v", null, String(plotted)),
                ),
              );
            }

            if (item.x !== undefined) {
              const reference = `${columnName(item.x.column)}${row}`;
              const formatCode =
                item.x.labelFormats.pointFormatCodes[index] ?? "General";
              const styleIndex = numberFormatStyleIndices.get(formatCode);
              if (x !== null && x !== undefined) {
                addCell(
                  row,
                  el(
                    "c",
                    {
                      r: reference,
                      s: styleIndex,
                    },
                    el("v", null, String(x)),
                  ),
                );
              } else if (styleIndex !== undefined) {
                // Keep the blank slot formatted for a future workbook edit without adding a value.
                addCell(row, el("c", { r: reference, s: styleIndex }));
              }
            }
            if (y !== null && y !== undefined && item.y !== undefined) {
              addCell(
                row,
                el(
                  "c",
                  { r: `${columnName(item.y.column)}${row}` },
                  el("v", null, String(y)),
                ),
              );
            }
          }
          continue;
        }
        const category = series;
        for (let index = 0; index < category.values.length; index += 1) {
          if (item.value === undefined) continue;
          const value = category.values[index] ?? item.value.missingValue;
          if (value === undefined) continue;
          const row = index + 2;
          addCell(
            row,
            el(
              "c",
              {
                r: `${columnName(item.value.column)}${row}`,
                t: value === "#N/A" ? "e" : undefined,
              },
              el("v", null, String(value)),
            ),
          );
        }
      }
    }
    for (const channel of channels) {
      for (let index = 0; index < channel.pointCount; index += 1) {
        const value = channel.values[index];
        if (value === null || value === undefined) continue;
        addCell(
          index + 2,
          el(
            "c",
            { r: `${columnName(channel.column - 1)}${index + 2}` },
            el("v", null, String(value)),
          ),
        );
      }
    }
    rowXml = [...rows.entries()]
      .sort(([left], [right]) => left - right)
      .map(([row, items]) => worksheetRow(row, items));
  }
  const parts: Record<string, XmlElement> = {
    "[Content_Types].xml": el(
      "Types",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/content-types" },
      el("Default", {
        Extension: "rels",
        ContentType: "application/vnd.openxmlformats-package.relationships+xml",
      }),
      el("Default", { Extension: "xml", ContentType: "application/xml" }),
      el("Override", {
        PartName: "/xl/workbook.xml",
        ContentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
      }),
      el("Override", {
        PartName: "/xl/worksheets/sheet1.xml",
        ContentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
      }),
      el("Override", {
        PartName: "/xl/styles.xml",
        ContentType:
          "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
      }),
    ),
    "_rels/.rels": el(
      "Relationships",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
      el("Relationship", {
        Id: "rId1",
        Type: `${officeRelationships}/officeDocument`,
        Target: "xl/workbook.xml",
      }),
    ),
    "xl/workbook.xml": el(
      "workbook",
      { xmlns: spreadsheet, "xmlns:r": officeRelationships },
      el(
        "sheets",
        null,
        el("sheet", { name: sheet, sheetId: 1, "r:id": "rId1" }),
      ),
    ),
    "xl/_rels/workbook.xml.rels": el(
      "Relationships",
      { xmlns: "http://schemas.openxmlformats.org/package/2006/relationships" },
      el("Relationship", {
        Id: "rId1",
        Type: `${officeRelationships}/worksheet`,
        Target: "worksheets/sheet1.xml",
      }),
      el("Relationship", {
        Id: "rId2",
        Type: `${officeRelationships}/styles`,
        Target: "styles.xml",
      }),
    ),
    "xl/worksheets/sheet1.xml": el(
      "worksheet",
      { xmlns: spreadsheet },
      cells.plottedSizeColumns.length > 0 &&
        el(
          "cols",
          null,
          el("col", {
            min: cells.plottedSizeColumns[0]! + 1,
            max: cells.plottedSizeColumns.at(-1)! + 1,
            hidden: true,
          }),
        ),
      el("sheetData", null, header, rowXml),
    ),
    "xl/styles.xml": el(
      "styleSheet",
      { xmlns: spreadsheet },
      numberFormats.length === 0
        ? undefined
        : el(
            "numFmts",
            { count: numberFormats.length },
            numberFormats.map((formatCode) =>
              el("numFmt", {
                numFmtId: numberFormatIds.get(formatCode),
                formatCode,
              }),
            ),
          ),
      el(
        "fonts",
        { count: 1 },
        el("font", null, el("sz", { val: 11 }), el("name", { val: "Calibri" })),
      ),
      el(
        "fills",
        { count: 2 },
        el("fill", null, el("patternFill", { patternType: "none" })),
        el("fill", null, el("patternFill", { patternType: "gray125" })),
      ),
      el(
        "borders",
        { count: 1 },
        el(
          "border",
          null,
          el("left"),
          el("right"),
          el("top"),
          el("bottom"),
          el("diagonal"),
        ),
      ),
      el(
        "cellStyleXfs",
        { count: 1 },
        el("xf", { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 }),
      ),
      el(
        "cellXfs",
        { count: numberFormats.length + 1 },
        el("xf", { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0 }),
        numberFormats.map((formatCode) =>
          el("xf", {
            numFmtId: numberFormatIds.get(formatCode),
            fontId: 0,
            fillId: 0,
            borderId: 0,
            xfId: 0,
            applyNumberFormat: true,
          }),
        ),
      ),
    ),
  };
  const mtime = new Date("2020-01-01T00:00:00Z");
  return zipSync(
    Object.fromEntries(
      Object.entries(parts).map(([path, xml]) => [
        path,
        [strToU8(serialize(xml)), { mtime }],
      ]),
    ),
  );
}
