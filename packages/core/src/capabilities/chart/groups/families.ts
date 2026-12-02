import type { ChartKind } from "#chart/chart-types.ts";

/** Every stage dispatches on the native group kind using the same family boundary. */
export const chartFamilyByKind = {
  column: "bar-column",
  bar: "bar-column",
  line: "line-area",
  area: "line-area",
  pieOfPie: "of-pie",
  barOfPie: "of-pie",
  pie: "pie-doughnut",
  doughnut: "pie-doughnut",
  stock: "stock",
  radar: "radar",
  bubble: "bubble",
  scatter: "scatter",
} as const satisfies Record<ChartKind, string>;

type Family = (typeof chartFamilyByKind)[ChartKind];
type FamilyKind<F extends Family> = {
  [K in ChartKind]: (typeof chartFamilyByKind)[K] extends F ? K : never;
}[ChartKind];

export type FamilyHandlers<
  Group extends { kind: ChartKind },
  Context,
  Result,
> = {
  [F in Family]: (
    group: Extract<Group, { kind: FamilyKind<F> }>,
    context: Context,
  ) => Result;
};

export function visitChartGroup<
  Group extends { kind: ChartKind },
  Context,
  Result,
>(
  group: Group,
  context: Context,
  handlers: FamilyHandlers<Group, Context, Result>,
): Result {
  // The kind-to-family table selects the same discriminant used by Extract above.
  const handler = handlers[chartFamilyByKind[group.kind]] as (
    value: Group,
    ctx: Context,
  ) => Result;
  return handler(group, context);
}
