import { strFromU8, unzipSync } from "fflate";

import {
  R_NS,
  type XmlElementCursor,
  parseRelationshipsXml,
  parseXmlPart,
  relsPathFor,
  resolvePartPath,
} from "#/kernel/pptx-read/index.ts";

import { directElementChild } from "./chart-import-fields.ts";
import { columnName } from "./workbook.ts";

export const SPREADSHEET_NS =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

const MAX_EXCEL_ROW = 1_048_576;
const MAX_EXCEL_COLUMN = 16_384;
const MAX_WORKBOOK_RANGE_CELLS = 100_000;

type XmlElement = XmlElementCursor["element"];

export type EmbeddedWorksheet = {
  readonly cells: ReadonlyMap<string, XmlElement>;
  readonly hiddenCols: readonly XmlElement[];
};

export type EmbeddedWorkbook = {
  readonly getWorksheet: (sheetName: string) => EmbeddedWorksheet | undefined;
  readonly readNumericRange: (formula: string) => readonly string[] | undefined;
};

type ParsedSheetRange = {
  readonly sheetName: string;
  readonly minCol: number;
  readonly maxCol: number;
  readonly minRow: number;
  readonly maxRow: number;
};

/** Converts Excel column letters (`A`, `Z`, `AA`) into a 0-based column index. */
export function columnIndexFromName(letters: string): number {
  let index = 0;
  for (const ch of letters.toUpperCase()) {
    index = index * 26 + (ch.charCodeAt(0) - 64);
  }
  return index - 1;
}

function parseSheetRangeFormula(formula: string): ParsedSheetRange | undefined {
  const match =
    /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?$/u.exec(
      formula.trim(),
    );
  if (match === null) return undefined;
  const sheetName =
    match[1] !== undefined ? match[1].replaceAll("''", "'") : match[2]!;
  const startCol = columnIndexFromName(match[3]!);
  const startRow = Number(match[4]);
  const endCol =
    match[5] !== undefined ? columnIndexFromName(match[5]) : startCol;
  const endRow = match[6] !== undefined ? Number(match[6]) : startRow;
  if (
    !Number.isSafeInteger(startRow) ||
    !Number.isSafeInteger(endRow) ||
    startCol < 0 ||
    endCol < 0 ||
    startRow < 1 ||
    endRow < 1
  ) {
    return undefined;
  }
  const minCol = Math.min(startCol, endCol);
  const maxCol = Math.max(startCol, endCol);
  const minRow = Math.min(startRow, endRow);
  const maxRow = Math.max(startRow, endRow);
  if (
    maxCol >= MAX_EXCEL_COLUMN ||
    maxRow > MAX_EXCEL_ROW ||
    (maxRow - minRow + 1) * (maxCol - minCol + 1) > MAX_WORKBOOK_RANGE_CELLS
  ) {
    return undefined;
  }
  return { sheetName, minCol, maxCol, minRow, maxRow };
}

type WorkbookIndex = {
  readonly parts: Record<string, Uint8Array>;
  readonly sheetTargets: ReadonlyMap<string, string>;
};

function loadWorkbookIndex(bytes: Uint8Array): WorkbookIndex | undefined {
  const parts = unzipSync(bytes);
  let workbookPath = "xl/workbook.xml";
  const rootRels = parts["_rels/.rels"];
  if (rootRels !== undefined) {
    const officeDoc = parseRelationshipsXml(
      "_rels/.rels",
      strFromU8(rootRels),
    ).entries.find(
      (rel) =>
        rel.Type === `${R_NS}/officeDocument` && rel.TargetMode !== "External",
    );
    if (officeDoc !== undefined) {
      const resolved = resolvePartPath("", officeDoc.Target);
      if (resolved !== undefined) workbookPath = resolved;
    }
  }
  const workbookBytes = parts[workbookPath];
  const relsBytes = parts[relsPathFor(workbookPath)];
  if (workbookBytes === undefined || relsBytes === undefined) {
    return undefined;
  }
  const root = parseXmlPart(workbookPath, strFromU8(workbookBytes));
  const sheets = directElementChild(root, SPREADSHEET_NS, "sheets");
  if (sheets === undefined) return undefined;
  const rels = parseRelationshipsXml(
    relsPathFor(workbookPath),
    strFromU8(relsBytes),
  ).entries;
  const sheetTargets = new Map<string, string>();
  for (const child of Array.from(sheets.children)) {
    if (child.namespaceURI !== SPREADSHEET_NS || child.localName !== "sheet") {
      continue;
    }
    const name = child.getAttribute("name");
    const relId = child.getAttributeNS(R_NS, "id");
    if (!name || !relId) continue;
    const rel = rels.find(
      (entry) =>
        entry.Id === relId &&
        entry.Type === `${R_NS}/worksheet` &&
        entry.TargetMode !== "External",
    );
    const targetPath = rel && resolvePartPath(workbookPath, rel.Target);
    if (targetPath !== undefined) {
      sheetTargets.set(name, targetPath);
    }
  }
  return { parts, sheetTargets };
}

function parseWorksheet(path: string, bytes: Uint8Array): EmbeddedWorksheet {
  const worksheet = parseXmlPart(path, strFromU8(bytes));
  const cells = new Map<string, XmlElement>();
  for (const cell of Array.from(
    worksheet.getElementsByTagNameNS(SPREADSHEET_NS, "c"),
  )) {
    const ref = cell.getAttribute("r");
    if (ref) cells.set(ref.toUpperCase(), cell);
  }
  const hiddenCols = Array.from(
    worksheet.getElementsByTagNameNS(SPREADSHEET_NS, "col"),
  ).filter((col) => ["1", "true"].includes(col.getAttribute("hidden") ?? ""));
  return { cells, hiddenCols };
}

/**
 * Opens an embedded `.xlsx` workbook lazily and safely.
 *
 * Damaged or absent workbook parts return `undefined` so charts with valid XML caches never fail.
 */
export function openEmbeddedWorkbook(
  getBytes: () => Uint8Array | undefined,
): EmbeddedWorkbook {
  let index: WorkbookIndex | null | undefined;
  const worksheets = new Map<string, EmbeddedWorksheet | null>();

  const ensureIndex = (): WorkbookIndex | undefined => {
    if (index === undefined) {
      try {
        const bytes = getBytes();
        index = bytes ? (loadWorkbookIndex(bytes) ?? null) : null;
      } catch {
        // A damaged embedded workbook must not discard independently usable chart caches.
        index = null;
      }
    }
    return index ?? undefined;
  };

  const getWorksheet = (sheetName: string): EmbeddedWorksheet | undefined => {
    const cached = worksheets.get(sheetName);
    if (cached !== undefined) return cached ?? undefined;
    const loaded = ensureIndex();
    const targetPath = loaded?.sheetTargets.get(sheetName);
    const data = targetPath ? loaded?.parts[targetPath] : undefined;
    if (targetPath === undefined || data === undefined) {
      worksheets.set(sheetName, null);
      return undefined;
    }
    try {
      const sheet = parseWorksheet(targetPath, data);
      worksheets.set(sheetName, sheet);
      return sheet;
    } catch {
      worksheets.set(sheetName, null);
      return undefined;
    }
  };

  const readNumericRange = (formula: string): readonly string[] | undefined => {
    const parsed = parseSheetRangeFormula(formula);
    if (parsed === undefined) return undefined;
    const sheet = getWorksheet(parsed.sheetName);
    if (sheet === undefined) return undefined;
    const values: string[] = [];
    let hasValue = false;
    for (let row = parsed.minRow; row <= parsed.maxRow; row += 1) {
      for (let col = parsed.minCol; col <= parsed.maxCol; col += 1) {
        const cell = sheet.cells.get(`${columnName(col)}${row}`);
        const type = cell?.getAttribute("t") ?? "";
        if (cell === undefined || (type !== "" && type !== "n")) {
          values.push("");
          continue;
        }
        const raw = directElementChild(
          cell,
          SPREADSHEET_NS,
          "v",
        )?.textContent?.trim();
        if (raw !== undefined && raw !== "" && Number.isFinite(Number(raw))) {
          values.push(raw);
          hasValue = true;
        } else {
          values.push("");
        }
      }
    }
    return hasValue ? values : undefined;
  };

  return { getWorksheet, readNumericRange };
}
