import type { ThemeContext } from "#/kernel/capability.ts";
import { C_NS, type XmlElementCursor } from "#/kernel/pptx-read/index.ts";

import type { ChartAnalysisLine, ChartUpDownBars } from "./analysis-lines.ts";
import {
  readFrameShape,
  readIntVal,
  type ChartImportContext,
} from "./chart-import-fields.ts";
import { frameShape, shapeProperties } from "./native-style.ts";
import { el } from "./xml-tree.ts";

type LineTag = "dropLines" | "hiLowLines" | "serLines";
export function analysisLine(
  tag: LineTag,
  line: ChartAnalysisLine | undefined,
  theme: ThemeContext,
) {
  return line
    ? el(
        `c:${tag}`,
        null,
        typeof line === "object" ? shapeProperties(line, theme) : undefined,
      )
    : undefined;
}
export function readAnalysisLine(
  host: XmlElementCursor,
  tag: LineTag,
  ctx: ChartImportContext,
): ChartAnalysisLine | undefined {
  const node = host.child(C_NS, tag);
  if (!node) return undefined;
  const shape = readFrameShape(node, ctx);
  return "border" in shape
    ? shape.border === "none"
      ? false
      : shape.border
    : true;
}
export function upDownBars(
  value: boolean | ChartUpDownBars | undefined,
  theme: ThemeContext,
) {
  if (!value) return undefined;
  const bars = value === true ? {} : value;
  return el(
    "c:upDownBars",
    null,
    el("c:gapWidth", { val: bars.gapWidth ?? 150 }),
    el("c:upBars", null, frameShape(bars.up, theme)),
    el("c:downBars", null, frameShape(bars.down, theme)),
  );
}
export function readUpDownBars(
  host: XmlElementCursor,
  ctx: ChartImportContext,
): ChartUpDownBars | undefined {
  const node = host.child(C_NS, "upDownBars");
  if (!node) return undefined;
  const gap = readIntVal(node.child(C_NS, "gapWidth"));
  const up = node.child(C_NS, "upBars"),
    down = node.child(C_NS, "downBars");
  return {
    ...(gap !== undefined && gap >= 0 && gap <= 500 ? { gapWidth: gap } : {}),
    ...(up ? { up: readFrameShape(up, ctx) } : {}),
    ...(down ? { down: readFrameShape(down, ctx) } : {}),
  };
}
