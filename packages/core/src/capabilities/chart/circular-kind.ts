import type { ChartKind } from "./chart-schema-fields.ts";

export function isOfPieKind(kind: ChartKind): kind is "pieOfPie" | "barOfPie" {
  return kind === "pieOfPie" || kind === "barOfPie";
}

export function isCircularKind(
  kind: ChartKind,
): kind is "pie" | "doughnut" | "pieOfPie" | "barOfPie" {
  return kind === "pie" || kind === "doughnut" || isOfPieKind(kind);
}

export function isCircularGroup<G extends { readonly kind: ChartKind }>(
  group: G,
): group is Extract<G, { kind: "pie" | "doughnut" | "pieOfPie" | "barOfPie" }> {
  return isCircularKind(group.kind);
}
