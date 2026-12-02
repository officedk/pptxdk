import type {
  ChartDisplayBlanksAs,
  ChartKind,
  ScatterLine,
} from "./chart-types.ts";

type BlankValueGroup = {
  readonly kind: ChartKind;
  readonly stacking?: "stacked" | "percent" | undefined;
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
        (group.kind === "line" && group.stacking === undefined) ||
        (group.kind === "scatter" &&
          (group.line === "straight" || group.line === "smooth")),
    );
  }
  return (
    mode === "zero" ||
    groups.every(
      (group) =>
        (group.kind !== "line" && group.kind !== "area") ||
        group.stacking === undefined,
    )
  );
}
