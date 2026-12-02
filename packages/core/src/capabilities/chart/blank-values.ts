import type { ParsedChart } from "./chart-model.ts";
import type {
  ChartDisplayBlanksAs,
  ChartKind,
  ScatterLine,
} from "./chart-types.ts";

type BlankValueGroup = {
  readonly kind: ChartKind;
  readonly stacking?:
    | "standard"
    | "clustered"
    | "stacked"
    | "percent"
    | undefined;
  readonly line?: ScatterLine | undefined;
};

/** Native blank-value policy applies to the entire chart. Only connecting series draw spans. */
export function supportsBlankValues(
  groups: readonly BlankValueGroup[],
  mode: ChartDisplayBlanksAs,
): boolean {
  if (mode === "span") {
    return groups.some(
      (group) =>
        (group.kind === "line" &&
          (group.stacking === undefined || group.stacking === "standard")) ||
        (group.kind === "scatter" &&
          (group.line === "straight" || group.line === "smooth")),
    );
  }
  return (
    mode === "zero" ||
    groups.every(
      (group) =>
        (group.kind !== "line" && group.kind !== "area") ||
        (group.stacking !== "stacked" && group.stacking !== "percent"),
    )
  );
}

/** PowerPoint's omitted mode plots gaps as zero. Stacked lines and areas require zero
 * display, even when another group in the same plot needs to suppress incomplete observations. */
export function nativeBlankDisplay(chart: ParsedChart) {
  if (chart.displayBlanksAs !== undefined) return chart.displayBlanksAs;
  if (
    chart.groups.some(
      (group) => group.kind === "stock" || group.kind === "bubble",
    )
  ) {
    return supportsBlankValues(chart.groups, "gap") ? "gap" : "zero";
  }
  return undefined;
}
