import { strFromU8, unzipSync } from "fflate";

import {
  C_NS,
  R_NS,
  type XmlElementCursor,
  parseXmlPart,
  parseRelationshipsXml,
  relsPathFor,
  resolvePartPath,
} from "#/kernel/pptx-read/index.ts";

import { directElementChild } from "../../chart-import-fields.ts";
import { columnName, plottedBubbleSizeFormula } from "../../workbook.ts";

const spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
type Element = XmlElementCursor["element"];

function readSheet(bytes: Uint8Array) {
  const workbookPath = "xl/workbook.xml";
  const parts = unzipSync(bytes);
  const workbook = parts[workbookPath];
  const rels = parts[relsPathFor(workbookPath)];
  if (!workbook || !rels) return undefined;
  const root = parseXmlPart(workbookPath, strFromU8(workbook));
  const sheets = directElementChild(root, spreadsheet, "sheets");
  const sheet = sheets && directElementChild(sheets, spreadsheet, "sheet");
  if (sheet?.getAttribute("name") !== "Sheet1") return undefined;
  const id = sheet.getAttributeNS(R_NS, "id");
  const relationship = parseRelationshipsXml(
    relsPathFor(workbookPath),
    strFromU8(rels),
  ).entries.find(
    (rel) =>
      rel.Id === id &&
      rel.Type === `${R_NS}/worksheet` &&
      rel.TargetMode === "Internal",
  );
  const path =
    relationship && resolvePartPath(workbookPath, relationship.Target);
  const data = path && parts[path];
  if (!path || !data) return undefined;
  const worksheet = parseXmlPart(path, strFromU8(data));
  const cells = new Map<string, Element>();
  for (const cell of Array.from(
    worksheet.getElementsByTagNameNS(spreadsheet, "c"),
  )) {
    const ref = cell.getAttribute("r");
    if (ref) cells.set(ref, cell);
  }
  const hidden = Array.from(
    worksheet.getElementsByTagNameNS(spreadsheet, "col"),
  ).filter((col) => ["1", "true"].includes(col.getAttribute("hidden") ?? ""));
  return { cells, hidden };
}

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
export function bubbleSizeReader(getWorkbook: () => Uint8Array | undefined) {
  let worksheet: ReturnType<typeof readSheet> | null;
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
    if (worksheet === undefined) {
      try {
        const bytes = getWorkbook();
        worksheet = bytes ? (readSheet(bytes) ?? null) : null;
      } catch {
        // A damaged embedded workbook must not discard the independently usable chart cache.
        worksheet = null;
      }
    }
    const sheet = worksheet;
    if (
      !sheet?.hidden.some(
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
        cell && directElementChild(cell, spreadsheet, "f")?.textContent;
      if (formula !== plottedBubbleSizeFormula(xName, sizeName, row))
        return null;
      const input = sheet.cells.get(`${sizeName}${row}`);
      if (!input || !["", "n"].includes(input.getAttribute("t") ?? ""))
        return null;
      const raw = directElementChild(
        input,
        spreadsheet,
        "v",
      )?.textContent?.trim();
      const value = raw ? Number(raw) : NaN;
      return Number.isFinite(value) ? value : null;
    });
  };
}
