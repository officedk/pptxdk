import type { Rect } from "#/kernel/capability.ts";
import type {
  ParsedCategoryAxis,
  ParsedChart,
  ParsedChartAxis,
  ParsedChartGroup,
  ParsedValueAxis,
} from "#chart/chart-model.ts";
import type { ChartDisplayBlanksAs } from "#chart/chart-types.ts";
import { isCircularGroup } from "#chart/circular-kind.ts";

import {
  calendarDay,
  dateTickLabel,
  defaultDateFormat,
  stepCalendarDay,
  isoFromSerial,
  type ChartTimeUnit,
} from "../date-axis.ts";
import { computeErrorBarBounds } from "./error-bars.ts";
import {
  collectCategoryFitPoints,
  collectScatterFitPoints,
  fitTrendline,
} from "./trendlines.ts";
import {
  assertNever,
  type AxisScale,
  type CategoryAxisScale,
  type ValueAxisScale,
} from "./types.ts";

function cleanNumber(value: number): number {
  if (Object.is(value, -0) || value === 0) return 0;
  return Number(value.toPrecision(12));
}

function niceStep(span: number): number {
  const safeSpan = span > 0 && Number.isFinite(span) ? span : 1;
  const rough = safeSpan / 5;
  const mag = 10 ** Math.floor(Math.log10(rough));
  const candidate =
    [1, 2, 2.5, 5, 10].find((c) => c * mag >= rough - 1e-12) ?? 10;
  return cleanNumber(candidate * mag);
}

function generateLinearTicks(
  min: number,
  max: number,
  step: number,
  maxCount = 50,
): number[] {
  if (!Number.isFinite(step) || step <= 0 || max <= min) {
    return [cleanNumber(min), cleanNumber(max)];
  }
  const count = Math.floor((max - min) / step + 1e-9) + 1;
  const effectiveStep =
    count > maxCount ? cleanNumber((max - min) / (maxCount - 1)) : step;
  const ticks: number[] = [];
  const limit = max + effectiveStep * 1e-6;
  for (let i = 0; i <= maxCount + 1; i += 1) {
    const val = cleanNumber(min + i * effectiveStep);
    if (val > limit) break;
    ticks.push(val);
  }
  if (ticks.length === 0) {
    ticks.push(cleanNumber(min), cleanNumber(max));
  }
  return ticks;
}

function collectAxisValues(
  axis: ParsedValueAxis,
  groups: readonly ParsedChartGroup[],
  displayBlanksAs: ChartDisplayBlanksAs | undefined,
): {
  readonly values: number[];
  readonly hasPercent: boolean;
  readonly hasBaselineZero: boolean;
} {
  const values: number[] = [];
  let hasPercent = false;
  let hasBaselineZero = false;

  for (const group of groups) {
    switch (group.kind) {
      case "column":
      case "bar":
      case "line":
      case "area": {
        if (group.axes.value !== axis) continue;
        if (
          group.kind === "column" ||
          group.kind === "bar" ||
          group.kind === "area"
        ) {
          hasBaselineZero = true;
        }
        const catCount = group.data.categories.length;
        if (group.stacking === "percent") {
          hasPercent = true;
          for (let i = 0; i < catCount; i += 1) {
            let posSum = 0;
            let negAbsSum = 0;
            for (const series of group.series) {
              const v = series.values[i];
              if (v === null || v === undefined || !Number.isFinite(v)) {
                continue;
              }
              if (v >= 0) posSum += v;
              else negAbsSum += -v;
            }
            const totalAbs = posSum + negAbsSum;
            if (totalAbs > 0) {
              values.push(posSum / totalAbs, -negAbsSum / totalAbs);
            }
          }
        } else if (group.stacking === "stacked") {
          for (let i = 0; i < catCount; i += 1) {
            let posSum = 0;
            let negSum = 0;
            let hasAny = false;
            for (const series of group.series) {
              const v = series.values[i];
              if (v === null || v === undefined || !Number.isFinite(v)) {
                continue;
              }
              hasAny = true;
              if (v >= 0) posSum += v;
              else negSum += v;
            }
            if (hasAny) values.push(posSum, negSum);
          }
        } else {
          for (const series of group.series) {
            for (const v of series.values) {
              if (v !== null && v !== undefined && Number.isFinite(v)) {
                values.push(v);
              } else if (v === null && displayBlanksAs === "zero") {
                values.push(0);
              }
            }
            for (const tl of series.trendlines ?? []) {
              if (tl.forward === undefined && tl.backward === undefined) {
                continue;
              }
              const model = fitTrendline(
                collectCategoryFitPoints(
                  series.values,
                  group.axes.category.spec.kind === "date"
                    ? series.categories
                    : undefined,
                ),
                tl,
              );
              if (model?.kind === "curve") {
                for (const xSample of [model.xMin, model.xMax]) {
                  const ySample = model.evalY(xSample);
                  if (Number.isFinite(ySample)) values.push(ySample);
                }
              }
            }
            if (series.errorBars !== undefined) {
              const bounds = computeErrorBarBounds(
                series.errorBars,
                series.values,
              );
              for (const b of bounds) {
                if (b.hasMinus && Number.isFinite(b.low)) values.push(b.low);
                if (b.hasPlus && Number.isFinite(b.high)) values.push(b.high);
              }
            }
          }
        }
        break;
      }
      case "stock":
      case "radar": {
        if (group.axes.value !== axis) break;
        if (group.kind === "radar") hasBaselineZero = true;
        for (const series of group.series)
          for (const value of series.values)
            if (value !== null) values.push(value);
        break;
      }
      case "bubble":
      case "scatter": {
        const isX = group.axes.x === axis;
        const isY = group.axes.y === axis;
        if (!isX && !isY) continue;
        const blanksZero =
          group.kind === "scatter" && displayBlanksAs === "zero";
        for (const series of group.series) {
          for (let i = 0; i < series.x.length; i += 1) {
            if (
              "size" in series &&
              (series.size[i] == null ||
                series.size[i] === 0 ||
                (series.size[i]! < 0 &&
                  group.kind === "bubble" &&
                  !group.showNegativeBubbles))
            )
              continue;
            const xVal = series.x[i];
            const yVal = series.y[i];
            if (blanksZero) {
              const coord = isX ? (xVal ?? 0) : (yVal ?? 0);
              if (Number.isFinite(coord)) values.push(coord);
            } else if (
              xVal !== null &&
              xVal !== undefined &&
              Number.isFinite(xVal) &&
              yVal !== null &&
              yVal !== undefined &&
              Number.isFinite(yVal)
            ) {
              values.push(isX ? xVal : yVal);
            }
          }
          for (const tl of series.trendlines ?? []) {
            if (tl.forward === undefined && tl.backward === undefined) {
              continue;
            }
            const model = fitTrendline(
              collectScatterFitPoints(series.x, series.y),
              tl,
            );
            if (model?.kind === "curve") {
              if (isX) {
                if (Number.isFinite(model.xMin)) values.push(model.xMin);
                if (Number.isFinite(model.xMax)) values.push(model.xMax);
              }
              if (isY) {
                for (const xSample of [model.xMin, model.xMax]) {
                  const ySample = model.evalY(xSample);
                  if (Number.isFinite(ySample)) values.push(ySample);
                }
              }
            }
          }
          const skipMask = series.x.map((xv, i) => {
            const yv = series.y[i];
            if (blanksZero) return false;
            return (
              xv === null ||
              xv === undefined ||
              !Number.isFinite(xv) ||
              yv === null ||
              yv === undefined ||
              !Number.isFinite(yv)
            );
          });
          if (isX && series.errorBars?.x !== undefined) {
            const bounds = computeErrorBarBounds(
              series.errorBars.x,
              series.x.map((v) => (v === null && blanksZero ? 0 : v)),
              { skipMask },
            );
            for (const b of bounds) {
              if (b.hasMinus && Number.isFinite(b.low)) values.push(b.low);
              if (b.hasPlus && Number.isFinite(b.high)) values.push(b.high);
            }
          }
          if (isY && series.errorBars?.y !== undefined) {
            const bounds = computeErrorBarBounds(
              series.errorBars.y,
              series.y.map((v) => (v === null && blanksZero ? 0 : v)),
              { skipMask },
            );
            for (const b of bounds) {
              if (b.hasMinus && Number.isFinite(b.low)) values.push(b.low);
              if (b.hasPlus && Number.isFinite(b.high)) values.push(b.high);
            }
          }
        }
        break;
      }
      case "pie":
      case "pieOfPie":
      case "barOfPie":
      case "doughnut":
        break;
    }
  }

  return { values, hasPercent, hasBaselineZero };
}

export function buildCategoryAxisScale(
  axis: ParsedCategoryAxis,
  groups: readonly ParsedChartGroup[],
): CategoryAxisScale {
  let categories: readonly string[] = [];
  let hasCategoryGroup = false;
  let allArea = true;
  let nativeCrossing: "midCategory" | "between" | undefined;

  for (const group of groups) {
    if (
      group.kind === "scatter" ||
      group.kind === "bubble" ||
      isCircularGroup(group)
    ) {
      continue;
    }
    if (group.axes.category !== axis) continue;
    if (!hasCategoryGroup) {
      categories = group.data.categories;
    }
    hasCategoryGroup = true;
    nativeCrossing ??= group.axes.value.spec.crossBetween;
    if (group.kind !== "area") allArea = false;
  }

  const count = Math.max(1, categories.length);
  const crossBetween: "between" | "midCat" =
    nativeCrossing === "midCategory" ||
    (nativeCrossing === undefined && hasCategoryGroup && allArea && count > 1)
      ? "midCat"
      : "between";
  const reversed = axis.spec.reversed === true;
  const horizontal = axis.direction === "horizontal";

  const spec = axis.spec;
  if (spec.kind === "date") {
    const days = categories.map(calendarDay);
    const earliest = days.reduce((a, b) => Math.min(a, b), Infinity);
    const latest = days.reduce((a, b) => Math.max(a, b), -Infinity);
    const start = spec.min
      ? calendarDay(spec.min)
      : Number.isFinite(earliest)
        ? earliest
        : spec.max
          ? calendarDay(spec.max) - 1
          : 0;
    const end = spec.max
      ? calendarDay(spec.max)
      : Math.max(start, Number.isFinite(latest) ? latest : start);
    const base = spec.baseUnit ?? "days";
    const unit = spec.majorTimeUnit ?? base;
    const baseWidth = stepCalendarDay(start, 1, base) - start;
    const padding = crossBetween === "between" ? baseWidth / 2 : 0;
    const low = start - padding,
      span = Math.max(1, end - start + 2 * padding);
    const mapDay = (day: number) => {
      const t = (day - low) / span;
      return reversed ? 1 - t : t;
    };
    const mapScreen = (t: number, plot: Rect) =>
      horizontal ? plot.x + t * plot.width : plot.y + (1 - t) * plot.height;
    const ticks = (unit: ChartTimeUnit, step: number) => {
      const values: number[] = [];
      const approxCount =
        (end - start) /
        Math.max(1, stepCalendarDay(start, 1, unit) - start) /
        step;
      const stride = step * Math.max(1, Math.ceil(approxCount / 2048));
      for (let i = 0; ; i++) {
        const day = stepCalendarDay(start, i * stride, unit);
        if (!Number.isFinite(day) || day > end || day === values.at(-1)) break;
        values.push(day);
      }
      return values;
    };
    const autoStep = Math.max(
      1,
      Math.ceil((end - start) / (stepCalendarDay(start, 1, unit) - start) / 8),
    );
    const major = ticks(unit, spec.majorUnit ?? autoStep);
    const minor = ticks(
      spec.minorTimeUnit ?? base,
      spec.minorUnit ??
        Math.max(1, Math.floor((spec.majorUnit ?? autoStep) / 2)),
    );
    return {
      kind: "category",
      axis,
      categories: major.map((day) =>
        dateTickLabel(day, spec.numberFormat ?? defaultDateFormat),
      ),
      count,
      reversed,
      crossBetween,
      dateTicks: {
        major,
        minor,
        mapDay,
        mapSerial(serial) {
          return mapDay(
            serial - Number(serial >= 61) + calendarDay("1899-12-31"),
          );
        },
      },
      mapScreen,
      mapIndex: (index) => mapDay(days[index] ?? start),
      mapBoundary: (index) => mapDay((days[index] ?? end) - padding),
      indexToScreen: (index, plot) =>
        mapScreen(mapDay(days[index] ?? start), plot),
      labelToScreen: (index, plot) => mapScreen(mapDay(major[index]!), plot),
      slotSpan: (plot) =>
        ((horizontal ? plot.width : plot.height) * baseWidth) / span,
    };
  }

  const mapIndex = (index: number): number => {
    const rawT =
      crossBetween === "midCat" && count > 1
        ? index / (count - 1)
        : (index + 0.5) / count;
    return reversed ? 1 - rawT : rawT;
  };

  const mapBoundary = (boundary: number): number => {
    const rawT = boundary / count;
    return reversed ? 1 - rawT : rawT;
  };

  const mapScreen = (t: number, plot: Rect): number =>
    horizontal ? plot.x + t * plot.width : plot.y + (1 - t) * plot.height;

  return {
    kind: "category",
    axis,
    categories,
    count,
    crossBetween,
    reversed,
    mapIndex,
    mapBoundary,
    mapScreen,
    indexToScreen(index, plot) {
      return mapScreen(mapIndex(index), plot);
    },
    labelToScreen(index, plot) {
      return mapScreen(mapIndex(index), plot);
    },
    slotSpan(plot) {
      return (horizontal ? plot.width : plot.height) / count;
    },
  };
}

function buildValueAxisScale(
  axis: ParsedValueAxis,
  groups: readonly ParsedChartGroup[],
  displayBlanksAs: ChartDisplayBlanksAs | undefined,
): ValueAxisScale {
  const { values, hasPercent, hasBaselineZero } = collectAxisValues(
    axis,
    groups,
    displayBlanksAs,
  );
  const spec = axis.spec;
  const reversed = spec.reversed === true;
  const horizontal = axis.direction === "horizontal";
  const numberFormat = spec.numberFormat ?? (hasPercent ? "0%" : undefined);

  if (spec.logBase !== undefined) {
    const base = spec.logBase;
    const positive = values.filter((v) => v > 0);
    const rawMin = positive.length > 0 ? Math.min(...positive) : 1;
    const rawMax = positive.length > 0 ? Math.max(...positive) : base * base;
    const minExp = Math.floor(Math.log(rawMin) / Math.log(base) + 1e-12);
    const maxExp = Math.ceil(Math.log(rawMax) / Math.log(base) - 1e-12);
    let min =
      spec.min !== undefined && spec.min > 0
        ? spec.min
        : cleanNumber(base ** minExp);
    if (min <= 0 || !Number.isFinite(min)) min = 1;
    let max =
      spec.max !== undefined && spec.max > min
        ? spec.max
        : cleanNumber(base ** maxExp);
    if (max <= min || !Number.isFinite(max)) max = cleanNumber(min * base);

    const startExp = Math.floor(Math.log(min) / Math.log(base) + 1e-9);
    const endExp = Math.ceil(Math.log(max) / Math.log(base) - 1e-9);
    const spanExp = Math.max(1, endExp - startExp + 1);
    const stride = spanExp > 10 ? Math.ceil(spanExp / 8) : 1;
    const majorTicks: number[] = [];
    const minorTicks: number[] = [];
    for (let e = startExp; e <= endExp; e += 1) {
      const tick = cleanNumber(base ** e);
      if ((e - startExp) % stride === 0) {
        if (tick >= min * (1 - 1e-9) && tick <= max * (1 + 1e-9)) {
          majorTicks.push(tick);
        }
      }
      const subMax = Math.min(9, Math.floor(base) - 1);
      for (let m = 2; m <= subMax; m += 1) {
        const sub = cleanNumber(m * base ** e);
        if (sub > min * (1 + 1e-9) && sub < max * (1 - 1e-9)) {
          minorTicks.push(sub);
        }
      }
    }
    if (majorTicks.length < 2) {
      majorTicks.splice(0, majorTicks.length, min, max);
    }

    const logSpan = Math.log(max / min);
    const mapValue = (v: number): number => {
      if (v <= 0 || !Number.isFinite(v)) return reversed ? 1 : 0;
      const rawT = Math.log(v / min) / logSpan;
      return reversed ? 1 - rawT : rawT;
    };
    const mapScreen = (t: number, plot: Rect): number =>
      horizontal ? plot.x + t * plot.width : plot.y + (1 - t) * plot.height;

    return {
      kind: "value",
      axis,
      min,
      max,
      logBase: base,
      majorTicks,
      minorTicks,
      reversed,
      numberFormat,
      mapValue,
      mapScreen,
      valueToScreen(v, plot) {
        return mapScreen(mapValue(v), plot);
      },
      zeroValue() {
        return min;
      },
      zeroScreen(plot) {
        return mapScreen(mapValue(min), plot);
      },
    };
  }

  let rawMin = values.length > 0 ? Math.min(...values) : 0;
  let rawMax = values.length > 0 ? Math.max(...values) : 1;
  if (hasBaselineZero || values.length === 0) {
    rawMin = Math.min(0, rawMin);
    rawMax = Math.max(0, rawMax);
  }
  if (rawMin === rawMax) {
    if (rawMax === 0) {
      rawMin = 0;
      rawMax = 1;
    } else if (rawMax > 0) {
      rawMin = 0;
    } else {
      rawMax = 0;
    }
  }

  let majorUnit: number;
  let min: number;
  let max: number;

  if (hasPercent && spec.min === undefined && spec.max === undefined) {
    majorUnit = spec.majorUnit ?? 0.2;
    min =
      rawMin >= 0
        ? 0
        : Math.max(
            -1,
            cleanNumber(Math.floor(rawMin / majorUnit + 1e-12) * majorUnit),
          );
    max =
      rawMax <= 1
        ? 1
        : Math.min(
            1,
            cleanNumber(Math.ceil(rawMax / majorUnit - 1e-12) * majorUnit),
          );
    if (min >= max) max = cleanNumber(min + majorUnit);
  } else {
    const initialSpan = (spec.max ?? rawMax) - (spec.min ?? rawMin);
    majorUnit = spec.majorUnit ?? niceStep(initialSpan);
    min =
      spec.min ??
      cleanNumber(Math.floor(rawMin / majorUnit + 1e-12) * majorUnit);
    max =
      spec.max ??
      cleanNumber(Math.ceil(rawMax / majorUnit - 1e-12) * majorUnit);
    if (min >= max) max = cleanNumber(min + majorUnit);
    if (
      spec.majorUnit === undefined &&
      (spec.min !== undefined || spec.max !== undefined)
    ) {
      const tickEstimate = (max - min) / majorUnit;
      if (tickEstimate < 2 || tickEstimate > 12) {
        majorUnit = niceStep(max - min);
      }
    }
  }

  const minorUnit = spec.minorUnit ?? cleanNumber(majorUnit / 5);
  const majorTicks = generateLinearTicks(min, max, majorUnit, 40);
  const minorTicks =
    minorUnit > 0
      ? generateLinearTicks(min, max, minorUnit, 200).filter(
          (t) => !majorTicks.some((m) => Math.abs(m - t) <= majorUnit * 1e-6),
        )
      : [];

  const span = max - min;
  const mapValue = (v: number): number => {
    const rawT = (v - min) / span;
    return reversed ? 1 - rawT : rawT;
  };
  const mapScreen = (t: number, plot: Rect): number =>
    horizontal ? plot.x + t * plot.width : plot.y + (1 - t) * plot.height;
  const zeroVal = Math.max(min, Math.min(max, 0));

  return {
    kind: "value",
    axis,
    min,
    max,
    majorTicks,
    minorTicks,
    reversed,
    numberFormat,
    mapValue,
    mapScreen,
    valueToScreen(v, plot) {
      return mapScreen(mapValue(v), plot);
    },
    zeroValue() {
      return zeroVal;
    },
    zeroScreen(plot) {
      return mapScreen(mapValue(zeroVal), plot);
    },
  };
}

/** Computes axis scales for all axes in the parsed chart. */
export function buildAxisScales(
  parsed: ParsedChart,
): ReadonlyMap<string, AxisScale> {
  const result = new Map<string, AxisScale>();
  for (const axis of parsed.axes) {
    switch (axis.kind) {
      case "category":
        result.set(axis.name, buildCategoryAxisScale(axis, parsed.groups));
        break;
      case "value":
        result.set(
          axis.name,
          buildValueAxisScale(axis, parsed.groups, parsed.displayBlanksAs),
        );
        break;
    }
  }
  return result;
}

/** Resolves the normalized unreversed/reversed position of `axis` inside `crossScale`. */
export function resolveAxisCrossingNormalized(
  axis: ParsedChartAxis,
  crossScale: AxisScale,
): number {
  const crossing = axis.crossing;
  switch (crossScale.kind) {
    case "value": {
      if (crossing.kind === "crossesAt") {
        const clamped = Math.max(
          crossScale.min,
          Math.min(crossScale.max, crossing.value),
        );
        return crossScale.mapValue(clamped);
      }
      if (crossing.value === "min") {
        return crossScale.mapValue(crossScale.min);
      }
      if (crossing.value === "max") {
        return crossScale.mapValue(crossScale.max);
      }
      return crossScale.mapValue(crossScale.zeroValue());
    }
    case "category": {
      if (crossScale.dateTicks && crossing.kind === "crossesAt") {
        const iso = isoFromSerial(crossing.value);
        if (iso)
          return Math.max(
            0,
            Math.min(1, crossScale.dateTicks.mapDay(calendarDay(iso))),
          );
      }
      let rawT: number;
      if (crossing.kind === "crossesAt") {
        rawT =
          crossScale.crossBetween === "midCat" && crossScale.count > 1
            ? Math.max(
                0,
                Math.min(1, (crossing.value - 1) / (crossScale.count - 1)),
              )
            : Math.max(0, Math.min(1, (crossing.value - 1) / crossScale.count));
      } else if (crossing.value === "max") {
        rawT = 1;
      } else {
        rawT = 0;
      }
      return crossScale.reversed ? 1 - rawT : rawT;
    }
  }
  return assertNever(crossScale);
}

/** Resolves the screen coordinate of `axis` inside `crossScale` and `plot`. */
export function resolveAxisCrossingScreen(
  axis: ParsedChartAxis,
  crossScale: AxisScale,
  plot: Rect,
): number {
  const t = resolveAxisCrossingNormalized(axis, crossScale);
  return crossScale.mapScreen(t, plot);
}
