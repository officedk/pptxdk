import type { TextStyle } from "#/capabilities/shared/text-service.ts";
import type { Rect, ThemeContext } from "#/kernel/capability.ts";
import { mergeDataLabels } from "#chart/chart-labels.ts";
import type { ParsedChart } from "#chart/chart-model.ts";
import type { ChartLine } from "#chart/chart-types.ts";
import type { ChartDataLabelPosition } from "#chart/chart-types.ts";

import { formatChartNumber } from "./number-format.ts";
import { resolveChartLineStroke, strokeAttrs } from "./style.ts";
import {
  measureChartText,
  mergeChartTextStyle,
  renderChartTextSvg,
  resolveChartFontSizePixels,
  type ChartTextClipAllocator,
} from "./text-render.ts";
import type {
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
  const pad = 3;
  const labelH = Math.max(textHeight, 10);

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
      default: {
        const exhaustive: never = position;
        throw new Error(
          `Unsupported column label position: ${String(exhaustive)}`,
        );
      }
    }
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
    default: {
      const exhaustive: never = position;
      throw new Error(`Unsupported bar label position: ${String(exhaustive)}`);
    }
  }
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
    default: {
      const exhaustive: never = position;
      throw new Error(
        `Unsupported point label position: ${String(exhaustive)}`,
      );
    }
  }
}

function sliceLabelBox(options: {
  readonly anchor: PlottedSliceAnchor;
  readonly isDoughnut: boolean;
  readonly requestedPosition: ChartDataLabelPosition | undefined;
  readonly hasLeaderLines: boolean;
  readonly textWidth: number;
  readonly textHeight: number;
  readonly leaderSpec: boolean | ChartLine | undefined;
  readonly theme: ThemeContext;
}): {
  readonly placement: LabelPlacement;
  readonly leaderSvg: string;
} {
  const {
    anchor,
    isDoughnut,
    requestedPosition,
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

  let resolvedPos =
    requestedPosition ?? (hasLeaderLines ? "outsideEnd" : "bestFit");
  if (resolvedPos === "bestFit") {
    const midR = anchor.outerR * 0.62;
    const spanRad = (anchor.spanDeg * Math.PI) / 180;
    const chord = 2 * midR * Math.sin(Math.min(Math.PI / 2, spanRad / 2));
    const radial = (anchor.outerR - anchor.innerR) * 0.7;
    resolvedPos =
      !hasLeaderLines && spanRad >= 0.45 && w <= chord && h <= radial
        ? "center"
        : "outsideEnd";
  }

  switch (resolvedPos) {
    case "center": {
      const r = (anchor.innerR + anchor.outerR) * 0.56;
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
      break;
    default: {
      const exhaustive: never = resolvedPos;
      throw new Error(
        `Unsupported slice label position: ${String(exhaustive)}`,
      );
    }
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
  };
}

export function renderDataLabelsSvg(options: {
  readonly parsed: ParsedChart;
  readonly anchors: readonly PlottedPointAnchor[];
  readonly chartBox: Rect;
  readonly baseChartTextStyle: TextStyle | undefined;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
  readonly clipAllocator: ChartTextClipAllocator;
}): string {
  const {
    parsed,
    anchors,
    chartBox,
    baseChartTextStyle,
    theme,
    slideNumber,
    clipAllocator,
  } = options;
  const parts: string[] = [];

  for (const anchor of anchors) {
    const group = parsed.groups[anchor.groupIndex];
    if (group === undefined) continue;

    let series;
    if (anchor.kind === "bar") {
      if (group.kind !== "column" && group.kind !== "bar") continue;
      series = group.series[anchor.groupSeriesIndex];
    } else if (anchor.kind === "slice") {
      if (group.kind !== "pie" && group.kind !== "doughnut") continue;
      series = group.series[anchor.groupSeriesIndex];
    } else {
      if (
        group.kind !== "line" &&
        group.kind !== "area" &&
        group.kind !== "scatter"
      ) {
        continue;
      }
      series = group.series[anchor.groupSeriesIndex];
    }
    if (series === undefined) continue;

    const seriesMerged = mergeDataLabels(group.dataLabels, series.dataLabels);
    const pointMerged = mergeDataLabels(
      seriesMerged,
      series.points?.[anchor.pointIndex]?.dataLabels,
    );
    if (pointMerged === undefined || pointMerged === false) continue;

    const labelSegments: string[] = [];
    if (pointMerged.seriesName === true) {
      labelSegments.push(anchor.seriesName);
    }
    if (group.kind === "scatter") {
      if (
        pointMerged.xValue === true &&
        anchor.kind === "point" &&
        anchor.xValue !== undefined
      ) {
        labelSegments.push(
          formatChartNumber(anchor.xValue, pointMerged.numberFormat),
        );
      }
    } else if (pointMerged.category === true && anchor.category !== undefined) {
      labelSegments.push(anchor.category);
    }
    if (pointMerged.value === true) {
      labelSegments.push(
        formatChartNumber(anchor.value, pointMerged.numberFormat),
      );
    }
    if (pointMerged.percent === true && anchor.percent !== undefined) {
      labelSegments.push(
        formatChartNumber(anchor.percent, pointMerged.numberFormat ?? "0%"),
      );
    }
    if (labelSegments.length === 0) continue;

    const text = labelSegments.join(pointMerged.separator ?? ", ");
    const groupStyle =
      group.dataLabels !== undefined && group.dataLabels !== false
        ? group.dataLabels.style
        : undefined;
    const pointColor = series.points?.[anchor.pointIndex]?.labelColor;
    const style = mergeChartTextStyle(
      mergeChartTextStyle(baseChartTextStyle, groupStyle),
      pointColor === undefined ? undefined : { color: pointColor },
    );

    const measured = measureChartText({
      text,
      style,
      theme,
      slideNumber,
      labelPath: `Chart.groups[${anchor.groupIndex}].dataLabels`,
    });
    const fontPx = resolveChartFontSizePixels(style?.fontSize);
    const textH = Math.max(measured.height, fontPx * 1.15);

    let placement: LabelPlacement;
    if (anchor.kind === "bar") {
      placement = barLabelBox(
        anchor,
        pointMerged.position ??
          (group.kind === "column" || group.kind === "bar"
            ? group.stacking === "clustered"
              ? "outsideEnd"
              : "center"
            : "center"),
        measured.width,
        textH,
      );
    } else if (anchor.kind === "slice") {
      const leaderSpec =
        seriesMerged !== undefined && seriesMerged !== false
          ? seriesMerged.leaderLines
          : pointMerged.leaderLines;
      const slicePlacement = sliceLabelBox({
        anchor,
        isDoughnut: group.kind === "doughnut",
        requestedPosition: pointMerged.position,
        hasLeaderLines: leaderSpec !== undefined && leaderSpec !== false,
        textWidth: measured.width,
        textHeight: textH,
        leaderSpec,
        theme,
      });
      if (slicePlacement.leaderSvg !== "") {
        parts.push(slicePlacement.leaderSvg);
      }
      placement = slicePlacement.placement;
    } else {
      placement = pointLabelBox(
        anchor,
        pointMerged.position ??
          (group.kind === "scatter"
            ? "right"
            : group.kind === "area"
              ? "center"
              : "top"),
        measured.width,
        textH,
      );
    }

    parts.push(
      renderChartTextSvg({
        text,
        box: placement.box,
        style,
        theme,
        slideNumber,
        labelPath: `Chart.groups[${anchor.groupIndex}].dataLabels`,
        align: placement.align,
        verticalAlign: placement.verticalAlign,
        wrap: false,
        clipBox: chartBox,
        clipAllocator,
      }),
    );
  }

  return parts.join("");
}
