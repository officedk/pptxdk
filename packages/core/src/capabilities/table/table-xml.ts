import {
  emitFillXml,
  type ResolvedFill,
  type ShapeBox,
} from "#/capabilities/shared/visual.ts";
import type {
  CapabilityResource,
  NativePlaceholderRef,
  ResolvedColor,
} from "#/kernel/capability.ts";
import {
  placeholderRefXml,
  pxToEmu,
  resolvedColorXml,
  xmlEscape,
} from "#/kernel/pptx-write/xml.ts";

const tableUri = "http://schemas.openxmlformats.org/drawingml/2006/table";

/** Cell padding in pixels, already resolved by the table capability parser. */
export type TableCellPadding = {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
};

/** Resolved cell border; the table capability owns selection and validation of these values. */
export type TableCellBorder = {
  readonly color: ResolvedColor;
  readonly width: number;
  readonly dash: "solid" | "dash" | "sysDot";
};

/** Resolved per-side borders for a table cell (`top`, `right`, `bottom`, `left`). */
export type TableCellBorders = {
  readonly top?: TableCellBorder;
  readonly right?: TableCellBorder;
  readonly bottom?: TableCellBorder;
  readonly left?: TableCellBorder;
};

export type TableCellAlignment = "top" | "middle" | "bottom";

function lineXml(
  side: "L" | "R" | "T" | "B",
  border: TableCellBorder | undefined,
): string {
  if (border === undefined) return `<a:ln${side}><a:noFill/></a:ln${side}>`;
  const width = Math.max(1, pxToEmu(border.width));
  const dash =
    border.dash === "solid" ? "" : `<a:prstDash val="${border.dash}"/>`;
  return `<a:ln${side} w="${width}"><a:solidFill>${resolvedColorXml(border.color)}</a:solidFill>${dash}</a:ln${side}>`;
}

const tableCellVerticalAnchors = {
  top: "t",
  middle: "ctr",
  bottom: "b",
} as const satisfies Readonly<Record<TableCellAlignment, string>>;

/** Writes the resolved cell margins, vertical anchor, borders, and fill into a:tcPr. */
export function tableCellPropertiesXml(
  padding: TableCellPadding,
  vertical: TableCellAlignment,
  borders: TableCellBorders,
  fill: ResolvedFill,
  registerResource?: (resource: CapabilityResource) => string,
  box?: ShapeBox,
): string {
  const lines =
    lineXml("L", borders.left) +
    lineXml("R", borders.right) +
    lineXml("T", borders.top) +
    lineXml("B", borders.bottom);
  const anchor = tableCellVerticalAnchors[vertical];
  return `<a:tcPr marL="${pxToEmu(padding.left)}" marR="${pxToEmu(padding.right)}" marT="${pxToEmu(padding.top)}" marB="${pxToEmu(padding.bottom)}" anchor="${anchor}">${lines}${emitFillXml(fill, registerResource, box)}</a:tcPr>`;
}

/** Writes an empty continuation cell covered by a merged cell. */
export function emptyTableCellXml(lang?: string): string {
  const langAttr = lang !== undefined ? ` lang="${xmlEscape(lang)}"` : "";
  return `<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr${langAttr}/></a:p></a:txBody><a:tcPr/>`;
}

export type TableFrame = {
  readonly x: number;
  readonly y: number;
  readonly size?:
    | { readonly width: number; readonly height: number }
    | undefined;
};

/** Writes the native graphicFrame and a:tbl once the capability has resolved tracks and cell bodies. */
export function tableFrameXml(
  id: number,
  escapedName: string,
  frame: TableFrame,
  widths: readonly number[],
  heights: readonly number[],
  rows: readonly string[],
  linkXml: string,
  placeholder?: NativePlaceholderRef,
): string {
  const columnXml = widths
    .map((width) => `<a:gridCol w="${pxToEmu(width)}"/>`)
    .join("");
  const rowXml = rows
    .map((cells, row) => `<a:tr h="${pxToEmu(heights[row]!)}">${cells}</a:tr>`)
    .join("");
  const width =
    frame.size === undefined
      ? widths.reduce((sum, value) => sum + pxToEmu(value), 0)
      : pxToEmu(frame.size.width);
  const height =
    frame.size === undefined
      ? heights.reduce((sum, value) => sum + pxToEmu(value), 0)
      : pxToEmu(frame.size.height);
  const cNvGraphicFramePr =
    placeholder === undefined
      ? "<p:cNvGraphicFramePr/>"
      : '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>';
  const nvPr =
    placeholder === undefined
      ? "<p:nvPr/>"
      : `<p:nvPr>${placeholderRefXml(placeholder)}</p:nvPr>`;
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${escapedName}">${linkXml}</p:cNvPr>${cNvGraphicFramePr}${nvPr}</p:nvGraphicFramePr><p:xfrm><a:off x="${pxToEmu(frame.x)}" y="${pxToEmu(frame.y)}"/><a:ext cx="${width}" cy="${height}"/></p:xfrm><a:graphic><a:graphicData uri="${tableUri}"><a:tbl><a:tblPr/><a:tblGrid>${columnXml}</a:tblGrid>${rowXml}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}
