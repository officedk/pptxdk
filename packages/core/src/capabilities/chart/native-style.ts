import type { ColorValue, ThemeContext } from "#/kernel/capability.ts";
import { pxToEmu, resolvedColorXml } from "#/kernel/pptx-write/xml.ts";

import { chartFillXml } from "./chart-fill.ts";
import { chartLineDashValues } from "./chart-labels.ts";
import type { ChartLine, ChartMarker, ChartPlotArea } from "./chart-types.ts";
import { type XmlRaw, type XmlElement, el, raw } from "./xml-tree.ts";

function color(value: ColorValue, theme: ThemeContext): XmlRaw {
  return { raw: resolvedColorXml(theme.resolveColor(value)) };
}

export function chartLine(
  value: ChartLine | undefined,
  theme: ThemeContext,
): XmlElement | undefined {
  if (value === undefined) return undefined;
  return el(
    "a:ln",
    { w: pxToEmu(value.width ?? 1) },
    el("a:solidFill", null, color(value.color ?? "dk1", theme)),
    value.dash === undefined
      ? undefined
      : el("a:prstDash", { val: chartLineDashValues[value.dash] }),
  );
}

function markerShapeProperties(
  value: ChartMarker,
  theme: ThemeContext,
): XmlElement | undefined {
  if (value.fill === undefined && value.line === undefined) return undefined;
  return el(
    "c:spPr",
    null,
    value.fill === undefined ? undefined : raw(chartFillXml(value.fill, theme)),
    value.line === undefined ? undefined : chartLine(value.line, theme),
  );
}

export function chartMarker(
  value: boolean | ChartMarker | undefined,
  theme: ThemeContext,
  seriesMarker?: boolean | ChartMarker,
): XmlElement {
  if (value === undefined || value === false) {
    return el("c:marker", null, el("c:symbol", { val: "none" }));
  }
  const marker = value === true ? {} : value;
  const inherited = typeof seriesMarker === "object" ? seriesMarker : undefined;
  const size = marker.size ?? inherited?.size;
  return el(
    "c:marker",
    null,
    el("c:symbol", { val: marker.symbol ?? inherited?.symbol ?? "circle" }),
    size === undefined ? undefined : el("c:size", { val: size }),
    markerShapeProperties(marker, theme),
  );
}

export function shapeProperties(
  value: "none" | ChartLine | undefined,
  theme: ThemeContext,
): XmlElement | undefined {
  if (value === undefined) return undefined;
  return el(
    "c:spPr",
    null,
    value === "none"
      ? el("a:ln", null, el("a:noFill"))
      : chartLine(value, theme),
  );
}

export function frameShape(
  frame: Pick<ChartPlotArea, "fill" | "border"> | undefined,
  theme: ThemeContext,
): XmlElement | undefined {
  if (frame?.fill === undefined && frame?.border === undefined)
    return undefined;
  return el(
    "c:spPr",
    null,
    frame.fill === undefined ? undefined : raw(chartFillXml(frame.fill, theme)),
    frame.border === "none"
      ? el("a:ln", null, el("a:noFill"))
      : chartLine(frame.border, theme),
  );
}

export function transparent(): XmlElement {
  return el("c:spPr", null, el("a:noFill"), el("a:ln", null, el("a:noFill")));
}
