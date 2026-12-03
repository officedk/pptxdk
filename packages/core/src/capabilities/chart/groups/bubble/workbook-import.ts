import { C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import { directElementChild } from "../../chart-import-fields.ts";
import {
  SPREADSHEET_NS,
  type EmbeddedWorkbook,
} from "../../workbook-import.ts";
import { columnName, plottedBubbleSizeFormula } from "../../workbook.ts";

type Element = XmlElementCursor["element"];

function range(series: Element, dimension: string) {
  const source = directElementChild(series, C_NS, dimension);
  const ref = source && directElementChild(source, C_NS, "numRef");
  const formula = ref && directElementChild(ref, C_NS, "f")?.textContent;
  const match =
    formula && /^(?:Sheet1|'Sheet1')!\$([A-Z]+)\$2:\$\1\$(\d+)$/u.exec(formula);
  if (!match) return undefined;
  let column = 0;
  for (const letter of match[1]!)
    column = column * 26 + letter.charCodeAt(0) - 64;
  return { column, lastRow: Number(match[2]) };
}

/** Recover the editable size only from the hidden formula range the writer uses.
 * Ordinary bubble caches and unavailable workbook parts still import on their own. */
export function bubbleSizeReader(workbook: EmbeddedWorkbook) {
  return (series: Element, sizes: readonly (number | null)[]) => {
    if (!sizes.includes(null)) return sizes;
    const x = range(series, "xVal");
    const y = range(series, "yVal");
    const plotted = range(series, "bubbleSize");
    if (
      !x ||
      !y ||
      !plotted ||
      y.column !== x.column + 1 ||
      plotted.column <= y.column + 1 ||
      [x, y, plotted].some((r) => r.lastRow !== sizes.length + 1)
    )
      return sizes;
    const sheet = workbook.getWorksheet("Sheet1");
    if (
      !sheet?.hiddenCols.some(
        (col) =>
          Number(col.getAttribute("min")) <= plotted.column &&
          Number(col.getAttribute("max")) >= plotted.column,
      )
    )
      return sizes;
    const xName = columnName(x.column - 1);
    const sizeName = columnName(y.column);
    const plottedName = columnName(plotted.column - 1);
    return sizes.map((size, i) => {
      if (size !== null) return size;
      const row = i + 2;
      const cell = sheet.cells.get(`${plottedName}${row}`);
      const formula =
        cell && directElementChild(cell, SPREADSHEET_NS, "f")?.textContent;
      if (formula !== plottedBubbleSizeFormula(xName, sizeName, row))
        return null;
      const input = sheet.cells.get(`${sizeName}${row}`);
      if (!input || !["", "n"].includes(input.getAttribute("t") ?? ""))
        return null;
      const raw = directElementChild(
        input,
        SPREADSHEET_NS,
        "v",
      )?.textContent?.trim();
      const value = raw ? Number(raw) : NaN;
      return Number.isFinite(value) ? value : null;
    });
  };
}
