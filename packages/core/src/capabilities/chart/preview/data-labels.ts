import {
  measureParagraphMinContentWidth,
  type TextStyle,
} from "#/capabilities/shared/text-service.ts";
import type { Rect, ThemeContext } from "#/kernel/capability.ts";
import {
  chartDataLabelFieldOrder,
  defaultChartDataLabelSeparator,
  mergeDataLabels,
} from "#chart/chart-labels.ts";
import type {
  ParsedChart,
  ParsedOfPieGroup,
  ParsedDoughnutGroup,
  ParsedPieGroup,
} from "#chart/chart-model.ts";
import { formatChartNumber } from "#chart/chart-number-format.ts";
import type {
  ChartDataLabelPosition,
  ChartDataLabelSettings,
  ChartKind,
  ChartLine,
} from "#chart/chart-types.ts";

import { resolveChartLineStroke, strokeAttrs } from "./style.ts";
import {
  measureChartText,
  mergeChartTextStyle,
  reflowChartText,
  renderChartTextSvg,
  resolveChartFontSizePixels,
  type ChartTextClipAllocator,
  type MeasuredChartText,
} from "./text-render.ts";
import type {
  AxisScale,
  PlottedBarAnchor,
  PlottedCartesianPointAnchor,
  PlottedPointAnchor,
  PlottedSliceAnchor,
} from "./types.ts";

type LabelPlacement = {
  readonly box: Rect;
  readonly align: "left" | "center" | "right";
  readonly verticalAlign: "top" | "middle" | "bottom";
};

type BarLabelPosition = "center" | "insideEnd" | "insideBase" | "outsideEnd";

const BAR_LABEL_GAP = 3;
const BAR_LABEL_MIN_HEIGHT = 10;

function dataLabelTextHeight(
  measured: MeasuredChartText,
  style: TextStyle | undefined,
): number {
  return Math.max(
    measured.height,
    resolveChartFontSizePixels(style?.fontSize) * 1.15,
  );
}

const barLabelPositions = {
  center: "center",
  insideEnd: "insideEnd",
  insideBase: "insideBase",
  outsideEnd: "outsideEnd",
  bestFit: "outsideEnd",
  left: "outsideEnd",
  right: "outsideEnd",
  bottom: "outsideEnd",
  top: "outsideEnd",
} satisfies Readonly<Record<ChartDataLabelPosition, BarLabelPosition>>;

function barLabelBox(
  anchor: PlottedBarAnchor,
  requestedPosition: ChartDataLabelPosition,
  textWidth: number,
  textHeight: number,
): LabelPlacement {
  const position = barLabelPositions[requestedPosition];
  const pad = BAR_LABEL_GAP;
  const labelH = Math.max(textHeight, BAR_LABEL_MIN_HEIGHT);

  if (!anchor.horizontal) {
    const colW = Math.max(anchor.width, textWidth + 2);
    const colX = anchor.x + (anchor.width - colW) / 2;
    const endIsTop = anchor.valueEndSide === "top";
    switch (position) {
      case "center":
        return {
          box: {
            x: colX,
            y: anchor.y,
            width: colW,
            height: Math.max(anchor.height, labelH),
          },
          align: "center",
          verticalAlign: "middle",
        };
      case "insideEnd": {
        const y = endIsTop
          ? anchor.y + pad
          : anchor.y + anchor.height - labelH - pad;
        return {
          box: { x: colX, y, width: colW, height: labelH },
          align: "center",
          verticalAlign: endIsTop ? "top" : "bottom",
        };
      }
      case "insideBase": {
        const y = endIsTop
          ? anchor.y + anchor.height - labelH - pad
          : anchor.y + pad;
        return {
          box: { x: colX, y, width: colW, height: labelH },
          align: "center",
          verticalAlign: endIsTop ? "bottom" : "top",
        };
      }
      case "outsideEnd": {
        const y = endIsTop
          ? anchor.y - labelH - pad
          : anchor.y + anchor.height + pad;
        return {
          box: { x: colX, y, width: colW, height: labelH },
          align: "center",
          verticalAlign: endIsTop ? "bottom" : "top",
        };
      }
    }
    const exhaustive: never = position;
    throw new Error(`Unsupported column label position: ${String(exhaustive)}`);
  }

  const barW = Math.max(textWidth + pad * 2, 12);
  const barY = anchor.y + (anchor.height - labelH) / 2;
  const endIsRight = anchor.valueEndSide === "right";
  switch (position) {
    case "center":
      return {
        box: {
          x: anchor.x,
          y: barY,
          width: Math.max(anchor.width, barW),
          height: labelH,
        },
        align: "center",
        verticalAlign: "middle",
      };
    case "insideEnd": {
      const x = endIsRight
        ? anchor.x + anchor.width - barW - pad
        : anchor.x + pad;
      return {
        box: { x, y: barY, width: barW, height: labelH },
        align: endIsRight ? "right" : "left",
        verticalAlign: "middle",
      };
    }
    case "insideBase": {
      const x = endIsRight
        ? anchor.x + pad
        : anchor.x + anchor.width - barW - pad;
      return {
        box: { x, y: barY, width: barW, height: labelH },
        align: endIsRight ? "left" : "right",
        verticalAlign: "middle",
      };
    }
    case "outsideEnd": {
      const x = endIsRight
        ? anchor.x + anchor.width + pad
        : anchor.x - barW - pad;
      return {
        box: { x, y: barY, width: barW, height: labelH },
        align: endIsRight ? "left" : "right",
        verticalAlign: "middle",
      };
    }
  }
  const exhaustive: never = position;
  throw new Error(`Unsupported bar label position: ${String(exhaustive)}`);
}

function pointLabelBox(
  anchor: PlottedCartesianPointAnchor,
  position: ChartDataLabelPosition,
  textWidth: number,
  textHeight: number,
): LabelPlacement {
  const offset = (anchor.markerRadius ?? 1.5) + 4;
  const w = Math.max(textWidth + 4, 12);
  const h = Math.max(textHeight, 10);

  switch (position) {
    case "center":
      return {
        box: { x: anchor.x - w / 2, y: anchor.y - h / 2, width: w, height: h },
        align: "center",
        verticalAlign: "middle",
      };
    case "bottom":
      return {
        box: { x: anchor.x - w / 2, y: anchor.y + offset, width: w, height: h },
        align: "center",
        verticalAlign: "top",
      };
    case "left":
      return {
        box: {
          x: anchor.x - offset - w,
          y: anchor.y - h / 2,
          width: w,
          height: h,
        },
        align: "right",
        verticalAlign: "middle",
      };
    case "right":
      return {
        box: {
          x: anchor.x + offset,
          y: anchor.y - h / 2,
          width: w,
          height: h,
        },
        align: "left",
        verticalAlign: "middle",
      };
    case "insideEnd":
    case "insideBase":
    case "outsideEnd":
    case "bestFit":
    case "top":
      return {
        box: {
          x: anchor.x - w / 2,
          y: anchor.y - offset - h,
          width: w,
          height: h,
        },
        align: "center",
        verticalAlign: "bottom",
      };
  }
  const exhaustive: never = position;
  throw new Error(`Unsupported point label position: ${String(exhaustive)}`);
}

function sliceLabelCenterRadius(anchor: PlottedSliceAnchor): number {
  return (anchor.innerR + anchor.outerR) * 0.56;
}

function sliceLabelWidthAtHeight(
  anchor: PlottedSliceAnchor,
  radius: number,
  height: number,
  verticalOffset: number,
): number {
  const cosMid = Math.cos(anchor.midAngleRad);
  const sinMid = Math.sin(anchor.midAngleRad);
  const centerX = radius * cosMid;
  const centerY = radius * sinMid + verticalOffset;
  const farY = Math.abs(centerY) + height / 2;
  const squaredRoom = anchor.outerR ** 2 - farY ** 2;
  if (squaredRoom <= 0) return 0;
  let halfWidth = Math.sqrt(squaredRoom) - Math.abs(centerX);

  if (anchor.spanDeg < 359.999) {
    // Fit the whole label rectangle inside the circle and the sector edges.
    // For reflex sectors, the centered semicircle gives a conservative interior.
    const halfSpan = (Math.min(anchor.spanDeg, 180) * Math.PI) / 360;
    const sinHalf = Math.sin(halfSpan);
    const cosHalf = Math.cos(halfSpan);
    for (const side of [-1, 1]) {
      const normalX = sinHalf * cosMid - side * cosHalf * sinMid;
      const normalY = sinHalf * sinMid + side * cosHalf * cosMid;
      const clearance =
        centerX * normalX +
        centerY * normalY -
        (Math.abs(normalY) * height) / 2;
      if (clearance < 0) return 0;
      if (Math.abs(normalX) > 1e-6) {
        halfWidth = Math.min(halfWidth, clearance / Math.abs(normalX));
      }
    }
  }
  return Math.max(0, 2 * halfWidth);
}

function fitSliceLabel(
  anchor: PlottedSliceAnchor,
  natural: MeasuredChartText,
  radius: number,
  fontSize: number,
  verticalOffset: number,
  minContentWidth: number,
): MeasuredChartText | undefined {
  let measured = natural;
  while (true) {
    // Each centered line has its own chord clearance. Exclude the leading above and
    // below the line when testing the space needed by its letters.
    let top = verticalOffset - measured.height / 2;
    let availableWidth = Number.POSITIVE_INFINITY;
    let fits = true;
    for (const paragraph of measured.layout.paragraphs) {
      for (const line of paragraph.lines) {
        const room = sliceLabelWidthAtHeight(
          anchor,
          radius,
          Math.min(fontSize, paragraph.lineHeight),
          top + paragraph.lineHeight / 2,
        );
        if (line.width > room + 0.01) fits = false;
        availableWidth = Math.min(availableWidth, room);
        top += paragraph.lineHeight;
      }
      top += paragraph.spacingAfter;
    }
    if (fits) return measured;
    if (availableWidth + 0.01 < minContentWidth) return undefined;

    const wrapped = reflowChartText(measured, availableWidth);
    if (wrapped.height <= measured.height) return undefined;
    measured = wrapped;
  }
}

function sliceLabelBox(options: {
  readonly anchor: PlottedSliceAnchor;
  readonly isDoughnut: boolean;
  readonly requestedPosition: ChartDataLabelPosition;
  readonly centerRadius: number;
  readonly centerVerticalOffset: number;
  readonly hasLeaderLines: boolean;
  readonly textWidth: number;
  readonly textHeight: number;
  readonly leaderSpec: boolean | ChartLine | undefined;
  readonly theme: ThemeContext;
}): {
  readonly placement: LabelPlacement;
  readonly leaderSvg: string;
  readonly outside?: true;
} {
  const {
    anchor,
    isDoughnut,
    requestedPosition,
    centerRadius,
    centerVerticalOffset,
    hasLeaderLines,
    textWidth,
    textHeight,
    leaderSpec,
    theme,
  } = options;
  const w = Math.max(textWidth + 4, 12);
  const h = Math.max(textHeight, 10);

  if (isDoughnut) {
    const r = (anchor.innerR + anchor.outerR) / 2;
    const lx = anchor.cx + r * Math.cos(anchor.midAngleRad);
    const ly = anchor.cy + r * Math.sin(anchor.midAngleRad);
    return {
      placement: {
        box: { x: lx - w / 2, y: ly - h / 2, width: w, height: h },
        align: "center",
        verticalAlign: "middle",
      },
      leaderSvg: "",
    };
  }

  switch (requestedPosition) {
    case "center": {
      const lx = anchor.cx + centerRadius * Math.cos(anchor.midAngleRad);
      const ly =
        anchor.cy +
        centerRadius * Math.sin(anchor.midAngleRad) +
        centerVerticalOffset;
      return {
        placement: {
          box: { x: lx - w / 2, y: ly - h / 2, width: w, height: h },
          align: "center",
          verticalAlign: "middle",
        },
        leaderSvg: "",
      };
    }
    case "insideEnd": {
      const r = Math.max(
        anchor.innerR + 2,
        anchor.outerR - Math.max(10, (anchor.outerR - anchor.innerR) * 0.25),
      );
      const lx = anchor.cx + r * Math.cos(anchor.midAngleRad);
      const ly = anchor.cy + r * Math.sin(anchor.midAngleRad);
      return {
        placement: {
          box: { x: lx - w / 2, y: ly - h / 2, width: w, height: h },
          align: "center",
          verticalAlign: "middle",
        },
        leaderSvg: "",
      };
    }
    case "insideBase":
    case "outsideEnd":
    case "left":
    case "right":
    case "top":
    case "bottom":
    case "bestFit":
      break;
  }

  const cosM = Math.cos(anchor.midAngleRad);
  const sinM = Math.sin(anchor.midAngleRad);
  const ax = anchor.cx + anchor.outerR * cosM;
  const ay = anchor.cy + anchor.outerR * sinM;
  const elbowR = anchor.outerR + 10;
  const ex = anchor.cx + elbowR * cosM;
  const ey = anchor.cy + elbowR * sinM;
  const isRight = cosM >= 0;
  const armLen = 8;
  const lx = isRight ? ex + armLen : ex - armLen;
  const ly = ey;

  let leaderSvg = "";
  if (hasLeaderLines && leaderSpec !== undefined && leaderSpec !== false) {
    const leaderStroke = resolveChartLineStroke(leaderSpec, theme, {
      color: "dk2",
      width: 1,
    });
    if (leaderStroke !== undefined) {
      leaderSvg = `<polyline points="${ax},${ay} ${ex},${ey} ${lx},${ly}" fill="none" ${strokeAttrs(leaderStroke)}/>`;
    }
  }

  return {
    placement: {
      box: isRight
        ? { x: lx + 2, y: ly - h / 2, width: w, height: h }
        : { x: lx - 2 - w, y: ly - h / 2, width: w, height: h },
      align: isRight ? "left" : "right",
      verticalAlign: "middle",
    },
    leaderSvg,
    outside: true,
  };
}

function getDataLabelText(
  pointMerged: ChartDataLabelSettings,
  kind: ChartKind,
  point: {
    readonly seriesName: string;
    readonly category?: string;
    readonly xValue?: number;
    readonly value: number;
    readonly percent?: number;
  },
): string | undefined {
  if (pointMerged.text !== undefined) return pointMerged.text;
  const fields = {
    seriesName: point.seriesName,
    category:
      kind === "scatter" || kind === "bubble" ? undefined : point.category,
    xValue: kind === "scatter" || kind === "bubble" ? point.xValue : undefined,
    value: point.value,
    percent: point.percent,
  };
  const labelSegments = chartDataLabelFieldOrder.flatMap((field) => {
    const value = fields[field];
    if (pointMerged[field] !== true || value === undefined) return [];
    const code =
      pointMerged.numberFormat ?? (field === "percent" ? "0%" : undefined);
    return [typeof value === "number" ? formatChartNumber(value, code) : value];
  });
  return labelSegments.length === 0
    ? undefined
    : labelSegments.join(
        pointMerged.separator ?? defaultChartDataLabelSeparator,
      );
}

/** Measures the extra top and bottom space needed by the column labels at the candidate plot height. */
export function measureOutsideEndColumnLabels(options: {
  readonly parsed: ParsedChart;
  readonly scales: ReadonlyMap<string, AxisScale>;
  readonly plotHeight: number;
  readonly baseChartTextStyle: TextStyle | undefined;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
}): { readonly top: number; readonly bottom: number } {
  const { parsed, scales, plotHeight, baseChartTextStyle, theme, slideNumber } =
    options;
  const margins = { top: 0, bottom: 0 };
  for (const [groupIndex, group] of parsed.groups.entries()) {
    if (group.kind !== "column" || group.stacking !== "clustered") continue;
    const scale = scales.get(group.axes.value.name);
    if (scale?.kind !== "value") continue;
    const baseline = scale.mapValue(scale.zeroValue());
    for (const series of group.series) {
      const seriesLabels = mergeDataLabels(group.dataLabels, series.dataLabels);
      for (const [index, value] of series.values.entries()) {
        if (
          value === null ||
          !Number.isFinite(value) ||
          (scale.logBase !== undefined && value <= 0)
        )
          continue;
        const label = mergeDataLabels(
          seriesLabels,
          series.points?.[index]?.dataLabels,
        );
        if (!label || (label.position ?? "outsideEnd") !== "outsideEnd")
          continue;
        const text = getDataLabelText(label, group.kind, {
          value,
          seriesName: series.name,
          category: group.data.categories[index] ?? "",
        });
        if (text === undefined || text === "") continue;
        const style = mergeChartTextStyle(baseChartTextStyle, label.style);
        const measured = measureChartText({
          text,
          style,
          theme,
          slideNumber,
          labelPath: `Chart.groups[${groupIndex}].dataLabels`,
        });
        const end = scale.mapValue(value);
        const side = end >= baseline ? "top" : "bottom";
        const room = Math.max(0, side === "top" ? 1 - end : end) * plotHeight;
        const labelHeight = Math.max(
          dataLabelTextHeight(measured, style),
          BAR_LABEL_MIN_HEIGHT,
        );
        margins[side] = Math.max(
          margins[side],
          labelHeight + BAR_LABEL_GAP - room,
        );
      }
    }
  }
  return margins;
}

export type PlacedDataLabel = {
  readonly text: string;
  readonly style: TextStyle | undefined;
  readonly placement: LabelPlacement;
  readonly measured: MeasuredChartText;
  readonly groupIndex: number;
  readonly leaderSvg?: string;
  readonly outside?: true;
};

export type DataLabelTextContext = {
  readonly baseChartTextStyle: TextStyle | undefined;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
};

export function layoutSliceDataLabels(
  group: ParsedPieGroup | ParsedDoughnutGroup | ParsedOfPieGroup,
  anchors: readonly PlottedSliceAnchor[],
  context: DataLabelTextContext,
): readonly PlacedDataLabel[] {
  const { baseChartTextStyle, theme, slideNumber } = context;
  const labels: PlacedDataLabel[] = [];
  for (const anchor of anchors) {
    const series = group.series[anchor.groupSeriesIndex]!;
    const seriesMerged = mergeDataLabels(group.dataLabels, series.dataLabels);
    const pointMerged = mergeDataLabels(
      seriesMerged,
      series.points?.[anchor.pointIndex]?.dataLabels,
    );
    if (pointMerged === undefined || pointMerged === false) continue;
    const text = getDataLabelText(pointMerged, group.kind, anchor);
    if (text === undefined || text.trim() === "") continue;

    const style = mergeChartTextStyle(baseChartTextStyle, pointMerged.style);
    const natural = measureChartText({
      text,
      style,
      theme,
      slideNumber,
      labelPath: `Chart.groups[${anchor.groupIndex}].dataLabels`,
    });
    const leaderSpec =
      seriesMerged !== undefined && seriesMerged !== false
        ? seriesMerged.leaderLines
        : pointMerged.leaderLines;
    const hasLeaderLines = leaderSpec !== undefined && leaderSpec !== false;
    const position =
      pointMerged.position ?? (hasLeaderLines ? "outsideEnd" : "bestFit");
    const fontSize = resolveChartFontSizePixels(natural.resolvedStyle.fontSize);
    const minimumHeight = fontSize * 1.15;
    let measured = natural;
    let centerRadius = sliceLabelCenterRadius(anchor);
    let centerVerticalOffset = 0;
    let resolvedPosition = position;
    if (group.kind !== "doughnut" && position === "bestFit") {
      const minContentWidth = Math.max(
        0,
        ...natural.paragraphs.map(measureParagraphMinContentWidth),
      );
      // Narrow sectors can have more room near the rim. A small vertical adjustment
      // can keep horizontal lines inside a sector even when its bisector is angled.
      const inwardOffset =
        (-Math.sign(Math.sin(anchor.midAngleRad)) * fontSize) / 3;
      for (const [radius, offset] of [
        [centerRadius, 0],
        [anchor.outerR * 0.65, 0],
        [anchor.outerR * 0.65, inwardOffset],
        [anchor.outerR * 0.72, 0],
        [anchor.outerR * 0.72, inwardOffset],
      ] as const) {
        const fitted = fitSliceLabel(
          anchor,
          natural,
          radius,
          fontSize,
          offset,
          minContentWidth,
        );
        if (fitted === undefined) continue;
        measured = fitted;
        centerRadius = radius;
        centerVerticalOffset = offset;
        resolvedPosition = "center";
        break;
      }
    }
    const label = sliceLabelBox({
      anchor,
      isDoughnut: group.kind === "doughnut",
      requestedPosition: resolvedPosition,
      centerRadius,
      centerVerticalOffset,
      hasLeaderLines,
      textWidth: measured.width,
      textHeight: Math.max(measured.height, minimumHeight),
      leaderSpec,
      theme,
    });
    labels.push({
      text,
      style,
      measured,
      groupIndex: anchor.groupIndex,
      ...label,
    });
  }
  return labels;
}

export function renderDataLabelsSvg(options: {
  readonly parsed: ParsedChart;
  readonly anchors: readonly PlottedPointAnchor[];
  readonly sliceLabels: readonly PlacedDataLabel[];
  readonly chartBox: Rect;
  readonly baseChartTextStyle: TextStyle | undefined;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
  readonly clipAllocator: ChartTextClipAllocator;
}): string {
  const {
    parsed,
    anchors,
    sliceLabels,
    chartBox,
    baseChartTextStyle,
    theme,
    slideNumber,
    clipAllocator,
  } = options;
  const labels = [...sliceLabels];

  for (const anchor of anchors) {
    if (anchor.kind === "slice") continue;
    const group = parsed.groups[anchor.groupIndex];
    if (group === undefined) continue;

    let series;
    if (anchor.kind === "bar") {
      switch (group.kind) {
        case "column":
        case "bar":
        case "barOfPie":
          series = group.series[anchor.groupSeriesIndex];
          break;
        case "line":
        case "area":
        case "radar":
        case "scatter":
        case "bubble":
        case "stock":
        case "pie":
        case "doughnut":
        case "pieOfPie":
          continue;
      }
    } else {
      switch (group.kind) {
        case "line":
        case "area":
        case "radar":
        case "scatter":
        case "bubble":
        case "stock":
          series = group.series[anchor.groupSeriesIndex];
          break;
        case "column":
        case "bar":
        case "pie":
        case "doughnut":
        case "pieOfPie":
        case "barOfPie":
          continue;
      }
    }
    if (series === undefined) continue;

    const seriesMerged = mergeDataLabels(group.dataLabels, series.dataLabels);
    const pointMerged = mergeDataLabels(
      seriesMerged,
      series.points?.[anchor.pointIndex]?.dataLabels,
    );
    if (pointMerged === undefined || pointMerged === false) continue;

    const text = getDataLabelText(pointMerged, group.kind, anchor);
    if (text === undefined) continue;
    const style = mergeChartTextStyle(baseChartTextStyle, pointMerged.style);

    const measured = measureChartText({
      text,
      style,
      theme,
      slideNumber,
      labelPath: `Chart.groups[${anchor.groupIndex}].dataLabels`,
    });
    const textH = dataLabelTextHeight(measured, style);

    let placement: LabelPlacement;
    if (anchor.kind === "bar") {
      placement = barLabelBox(
        anchor,
        pointMerged.position ??
          (group.kind === "column" || group.kind === "bar"
            ? group.stacking === "clustered"
              ? "outsideEnd"
              : "center"
            : group.kind === "barOfPie"
              ? "outsideEnd"
              : "center"),
        measured.width,
        textH,
      );
    } else {
      placement = pointLabelBox(
        anchor,
        pointMerged.position ??
          anchor.radialLabelSide ??
          (group.kind === "scatter" || group.kind === "bubble"
            ? "right"
            : group.kind === "area"
              ? "center"
              : "top"),
        measured.width,
        textH,
      );
    }

    labels.push({
      text,
      style,
      measured,
      groupIndex: anchor.groupIndex,
      placement,
    });
  }

  return labels
    .map(
      ({ text, style, measured, placement, groupIndex, leaderSvg = "" }) =>
        leaderSvg +
        renderChartTextSvg({
          text,
          box: placement.box,
          style,
          measured,
          theme,
          slideNumber,
          labelPath: `Chart.groups[${groupIndex}].dataLabels`,
          align: placement.align,
          verticalAlign: placement.verticalAlign,
          clipBox: chartBox,
          clipAllocator,
        }),
    )
    .join("");
}
