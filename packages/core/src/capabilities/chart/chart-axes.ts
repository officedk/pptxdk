import { isCircularGroup } from "#chart/circular-kind.ts";
import { CapabilityError } from "#/kernel/capability.ts";

import {
  type ParsedAxisCrossing,
  type ParsedCategoryAxis,
  type ParsedChartAxis,
  type ParsedValueAxis,
  type ResolvedCartesianAxes,
  type ResolvedScatterAxes,
} from "./chart-model.ts";
import { parseChartAxisBySchema } from "./chart-schemas.ts";
import type {
  ChartAxis,
  ChartAxisPosition,
  ChartGroup,
} from "./chart-types.ts";
import { polarChartIssue } from "./groups/radar/schema.ts";
const horizontalAxisPositions = ["bottom", "top"] as const;
const verticalAxisPositions = ["left", "right"] as const;
const nativeAxisIds = [111111, 222222, 333333, 444444] as const;

function fail(code: string, message: string, field?: string): never {
  throw new CapabilityError(code, message, undefined, { field });
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

type ParsedAxisDraft = {
  readonly name: string;
  readonly spec: ChartAxis;
  direction?: "horizontal" | "vertical";
  position?: ChartAxisPosition;
  crossing?: ParsedAxisCrossing;
  id?: number;
  crossAxisId?: number;
};

type ResolvedGroupAxes =
  | {
      readonly kind: "category";
      readonly category: ParsedAxisDraft;
      readonly value: ParsedAxisDraft;
    }
  | {
      readonly kind: "xy";
      readonly x: ParsedAxisDraft;
      readonly y: ParsedAxisDraft;
    };

const nativeAxisIdLimit = nativeAxisIds.length;

function axisEntries(
  value: unknown,
  groups: readonly ChartGroup[],
): {
  readonly entries: { name: string; spec: ChartAxis }[];
  readonly axisless: boolean;
} {
  const issue = polarChartIssue(groups, value);
  if (issue) fail("invalid-chart-axes", issue.message, issue.field);
  const xyOnly = groups.every(
    (group) => group.kind === "scatter" || group.kind === "bubble",
  );
  if (
    groups.every((group) => isCircularGroup(group))
  ) {
    if (groups.length !== 1) {
      fail(
        "unsupported-chart-group-combination",
        "Pie and doughnut charts support one chart group",
        "groups",
      );
    }
    if (value !== undefined) {
      fail(
        "invalid-chart-axes",
        "Pie and doughnut charts do not use category or value axes",
        "axes",
      );
    }
    return { entries: [], axisless: true };
  }
  if (
    groups.some((group) => isCircularGroup(group))
  ) {
    fail(
      "unsupported-chart-group-combination",
      "Pie and doughnut charts support one chart group",
      "groups",
    );
  }
  if (
    value === undefined &&
    !xyOnly &&
    new Set(groups.map((group) => group.kind)).size > 1
  ) {
    fail(
      "invalid-chart-axes",
      "Charts that combine different group kinds must declare chart-level axes and explicit group references",
      "axes",
    );
  }
  let entries: { name: string; spec: ChartAxis }[];
  if (value === undefined) {
    entries = xyOnly
      ? [
          { name: "x", spec: { kind: "value" } },
          { name: "y", spec: { kind: "value" } },
        ]
      : [
          { name: "category", spec: { kind: "category" } },
          { name: "value", spec: { kind: "value" } },
        ];
  } else {
    if (!isRecord(value))
      fail("invalid-axis", "Chart.axes must be an object", "axes");
    entries = Object.entries(value).map(([name, spec]) => {
      if (name.trim() === "") {
        fail(
          "invalid-axis",
          "Chart.axes names must be non-empty strings",
          "axes",
        );
      }
      if (!isRecord(spec)) {
        fail(
          "invalid-axis",
          `Chart.axes.${name} must be an object`,
          `axes.${name}`,
        );
      }
      const kind = spec["kind"];
      if (kind !== "category" && kind !== "date" && kind !== "value") {
        fail(
          "invalid-chart-axis-role",
          `Chart.axes.${name}.kind must be "category", "date", or "value"`,
          `axes.${name}.kind`,
        );
      }
      return {
        name,
        spec: parseChartAxisBySchema(spec, `axes.${name}`, kind),
      };
    });
  }
  if (entries.length === 0) {
    fail("invalid-axis", "Chart.axes must define at least one axis", "axes");
  }
  if (entries.length > nativeAxisIdLimit) {
    fail(
      "unsupported-chart-axis",
      "Office supports at most four chart axes per chart",
      "axes",
    );
  }
  // Polar plots default to visible spokes and radial grid rings on both output targets.
  if (groups[0]?.kind === "radar")
    entries = entries.map(({ name, spec }) => ({
      name,
      spec: { ...spec, gridlines: spec.gridlines ?? true },
    }));
  return { entries, axisless: false };
}

export type ResolvedParsedGroupAxes =
  | ({ readonly kind: "category" } & ResolvedCartesianAxes)
  | ({ readonly kind: "xy" } & ResolvedScatterAxes)
  | undefined;

export function parsedAxes(
  value: unknown,
  groups: readonly ChartGroup[],
): {
  axes: ParsedChartAxis[];
  groupAxes: ResolvedParsedGroupAxes[];
} {
  const { entries, axisless } = axisEntries(value, groups);
  if (axisless) {
    return { axes: [], groupAxes: groups.map(() => undefined) };
  }

  const entryByName = new Map(entries.map((entry) => [entry.name, entry]));
  const draftByName = new Map<string, ParsedAxisDraft>();
  const firstUse: ParsedAxisDraft[] = [];
  const resolvedGroups: ResolvedGroupAxes[] = [];

  const resolve = (
    name: string,
    expected: ChartAxis["kind"],
    label: string,
  ): ParsedAxisDraft => {
    const entry = entryByName.get(name);
    if (entry === undefined) {
      fail("unknown-chart-axis", `${label} references unknown axis "${name}"`);
    }
    if (entry.spec.kind !== expected) {
      fail(
        "invalid-chart-axis-role",
        `${label} references "${name}", which is not a ${expected} axis`,
        label,
      );
    }
    let draft = draftByName.get(name);
    if (draft === undefined) {
      draft = { name, spec: entry.spec };
      draftByName.set(name, draft);
    }
    if (!firstUse.includes(draft)) firstUse.push(draft);
    return draft;
  };

  const assignDirection = (
    axis: ParsedAxisDraft,
    direction: "horizontal" | "vertical",
  ): void => {
    if (axis.direction !== undefined && axis.direction !== direction) {
      fail(
        "invalid-chart-axes",
        `Chart axis "${axis.name}" cannot be both horizontal and vertical`,
        `axes.${axis.name}`,
      );
    }
    axis.direction = direction;
  };

  const defaultPair = (
    first: string,
    second: string,
    kind: "category" | "value",
  ) =>
    entries.length === 2 &&
    entryByName.get(first)?.spec.kind === kind &&
    entryByName.get(second)?.spec.kind === "value";

  for (const [groupIndex, group] of groups.entries()) {
    const label = `groups.${groupIndex}`;
    if (group.kind === "scatter" || group.kind === "bubble") {
      let references = group.axes;
      if (references === undefined) {
        if (!defaultPair("x", "y", "value")) {
          fail(
            "invalid-chart-axes",
            `${label} must reference chart-level X and Y axes`,
            `${label}.axes`,
          );
        }
        references = { x: "x", y: "y" };
      }
      const x = resolve(references.x, "value", `${label}.axes.x`);
      const y = resolve(references.y, "value", `${label}.axes.y`);
      if (x === y) {
        fail(
          "invalid-chart-axes",
          `${label} must reference distinct X and Y value axes`,
          `${label}.axes`,
        );
      }
      assignDirection(x, "horizontal");
      assignDirection(y, "vertical");
      resolvedGroups.push({ kind: "xy", x, y });
      continue;
    }

    let references = "axes" in group ? group.axes : undefined;
    if (references === undefined) {
      if (!defaultPair("category", "value", "category")) {
        fail(
          "invalid-chart-axes",
          `${label} must reference chart-level category and value axes`,
          `${label}.axes`,
        );
      }
      references = { category: "category", value: "value" };
    }
    const category = resolve(
      references.category,
      group.data.kind === "date-categories" ? "date" : "category",
      `${label}.axes.category`,
    );
    const valueAxis = resolve(references.value, "value", `${label}.axes.value`);
    if (category === valueAxis) {
      fail(
        "invalid-chart-axes",
        `${label} must reference distinct category and value axes`,
        `${label}.axes`,
      );
    }
    if (group.kind === "bar") {
      assignDirection(category, "vertical");
      assignDirection(valueAxis, "horizontal");
    } else {
      assignDirection(category, "horizontal");
      assignDirection(valueAxis, "vertical");
    }
    resolvedGroups.push({ kind: "category", category, value: valueAxis });
  }

  for (const entry of entries) {
    if (!firstUse.some((axis) => axis.name === entry.name)) {
      fail(
        "invalid-chart-axes",
        `Chart axis "${entry.name}" is not referenced by any chart group`,
        `axes.${entry.name}`,
      );
    }
  }

  const partnersByAxis = new Map<ParsedAxisDraft, ParsedAxisDraft[]>();
  const addPartner = (left: ParsedAxisDraft, right: ParsedAxisDraft) => {
    const leftPartners = partnersByAxis.get(left);
    if (leftPartners === undefined) partnersByAxis.set(left, [right]);
    else if (!leftPartners.includes(right)) leftPartners.push(right);
  };
  for (const group of resolvedGroups) {
    const first = group.kind === "category" ? group.category : group.x;
    const second = group.kind === "category" ? group.value : group.y;
    addPartner(first, second);
    addPartner(second, first);
  }
  const partnersOf = (axis: ParsedAxisDraft): readonly ParsedAxisDraft[] =>
    partnersByAxis.get(axis) ?? [];
  const sharesPartner = (left: ParsedAxisDraft, right: ParsedAxisDraft) =>
    partnersOf(left).some((partner) => partnersOf(right).includes(partner));

  const explicitCrossing = (
    axis: ParsedAxisDraft,
  ): ParsedAxisCrossing | undefined => {
    if (axis.spec.crossesAt !== undefined) {
      return { kind: "crossesAt", value: axis.spec.crossesAt };
    }
    if (axis.spec.crosses !== undefined) {
      return { kind: "crosses", value: axis.spec.crosses };
    }
    return undefined;
  };

  const positionAxes = new Map<ChartAxisPosition, ParsedAxisDraft[]>();
  const claimPosition = (
    axis: ParsedAxisDraft,
    position: ChartAxisPosition,
  ) => {
    const occupants = positionAxes.get(position) ?? [];
    axis.position = position;
    if (occupants.length === 0) positionAxes.set(position, [axis]);
    else occupants.push(axis);
  };
  for (const axis of firstUse) {
    const position = axis.spec.position;
    if (position === undefined) continue;
    const allowed =
      axis.direction === "horizontal"
        ? horizontalAxisPositions
        : verticalAxisPositions;
    if (!(allowed as readonly string[]).includes(position)) {
      fail(
        "invalid-chart-axes",
        `Chart axis "${axis.name}" position "${position}" does not match its ${axis.direction} direction`,
        `axes.${axis.name}.position`,
      );
    }
    claimPosition(axis, position);
  }
  for (const axis of firstUse) {
    if (axis.position !== undefined) continue;
    const allowed =
      axis.direction === "horizontal"
        ? horizontalAxisPositions
        : verticalAxisPositions;
    // Defaults may share a side when the axes share a perpendicular partner; explicit
    // requests are not forced to the same side.
    const shared = firstUse.find(
      (other) =>
        other !== axis &&
        other.position !== undefined &&
        other.direction === axis.direction &&
        sharesPartner(axis, other),
    );
    if (shared !== undefined) {
      claimPosition(axis, shared.position!);
      continue;
    }
    const position = allowed.find((item) => !positionAxes.has(item));
    if (position === undefined) {
      fail(
        "unsupported-chart-axis",
        `Office supports at most two independent ${axis.direction} axes per chart`,
        "axes",
      );
    }
    claimPosition(axis, position);
  }

  const maxSide = (direction: "horizontal" | "vertical") =>
    direction === "vertical" ? "right" : "top";
  const rawCrossingForPosition = (
    axis: ParsedAxisDraft,
    partner: ParsedAxisDraft,
    position: ChartAxisPosition,
  ): ParsedAxisCrossing => {
    const edgeRequested =
      axis.spec.position !== undefined || position === maxSide(axis.direction!);
    if (!edgeRequested) return { kind: "crosses", value: "autoZero" };
    const partnerReversed = partner.spec.reversed === true;
    if (axis.direction === "vertical") {
      const rightIsMax = !partnerReversed;
      return {
        kind: "crosses",
        value:
          position === "right"
            ? rightIsMax
              ? "max"
              : "min"
            : rightIsMax
              ? "min"
              : "max",
      };
    }
    const topIsMax = !partnerReversed;
    return {
      kind: "crosses",
      value:
        position === "top"
          ? topIsMax
            ? "max"
            : "min"
          : topIsMax
            ? "min"
            : "max",
    };
  };
  const positionForRawCrossing = (
    crossing: ParsedAxisCrossing,
    partner: ParsedAxisDraft,
    direction: "horizontal" | "vertical",
  ): ChartAxisPosition | undefined => {
    if (crossing.kind !== "crosses" || crossing.value === "autoZero") {
      return undefined;
    }
    const maxAtFarEnd = partner.spec.reversed !== true;
    if (direction === "vertical") {
      return (crossing.value === "max") === maxAtFarEnd ? "right" : "left";
    }
    return (crossing.value === "max") === maxAtFarEnd ? "top" : "bottom";
  };
  // A known finite value domain proves an interior crossing cannot realize an
  // explicit edge position. Unknown auto-scale domains stay undecided.
  const knownValueEndpoint = (
    crossing: ParsedAxisCrossing,
    partner: ParsedAxisDraft,
  ): "min" | "max" | undefined => {
    if (partner.spec.kind !== "value") return undefined;
    const min = partner.spec.min;
    const max = partner.spec.max;
    if (min === undefined || max === undefined || min === max) return undefined;
    if (crossing.kind === "crossesAt") {
      if (crossing.value === min) return "min";
      if (crossing.value === max) return "max";
      return undefined;
    }
    if (crossing.kind !== "crosses" || crossing.value !== "autoZero") {
      return undefined;
    }
    if (min === 0) return "min";
    if (max === 0) return "max";
    return undefined;
  };
  const crossesKnownValueInterior = (
    crossing: ParsedAxisCrossing,
    partner: ParsedAxisDraft,
  ): boolean => {
    if (partner.spec.kind !== "value") return false;
    const min = partner.spec.min;
    const max = partner.spec.max;
    if (min === undefined || max === undefined) return false;
    const low = Math.min(min, max);
    const high = Math.max(min, max);
    if (crossing.kind === "crossesAt") {
      return crossing.value > low && crossing.value < high;
    }
    return (
      crossing.kind === "crosses" &&
      crossing.value === "autoZero" &&
      low < 0 &&
      high > 0
    );
  };
  const sameCrossing = (left: ParsedAxisCrossing, right: ParsedAxisCrossing) =>
    left.kind === right.kind &&
    (left.kind === "crossesAt"
      ? right.kind === "crossesAt" && left.value === right.value
      : right.kind === "crosses" && left.value === right.value);

  // An author crossing on axis B positions B's perpendicular partner A. The raw OOXML
  // field lives on A and positions A in B's domain, so adapt authors to the raw owner.
  for (const axis of firstUse) {
    const desired = new Set<ChartAxisPosition>();
    for (const partner of partnersOf(axis)) {
      const crossing = explicitCrossing(partner);
      if (crossing === undefined) continue;
      if (axis.spec.position !== undefined) {
        if (crossesKnownValueInterior(crossing, partner)) {
          fail(
            "invalid-chart-axes",
            `Chart axis "${axis.name}" position "${axis.spec.position}" conflicts with the known interior crossing on "${partner.name}"`,
            `axes.${axis.name}.position`,
          );
        }
        const endpoint = knownValueEndpoint(crossing, partner);
        if (endpoint !== undefined) {
          const edge = positionForRawCrossing(
            { kind: "crosses", value: endpoint },
            partner,
            axis.direction!,
          );
          if (edge !== undefined && edge !== axis.spec.position) {
            fail(
              "invalid-chart-axes",
              `Chart axis "${axis.name}" position "${axis.spec.position}" conflicts with the known crossing endpoint on "${partner.name}"`,
              `axes.${axis.name}.position`,
            );
          }
        }
      }
      const position = positionForRawCrossing(
        crossing,
        partner,
        axis.direction!,
      );
      if (position !== undefined) desired.add(position);
    }
    if (desired.size > 1) {
      fail(
        "invalid-chart-axes",
        `Explicit crossings on axes crossing "${axis.name}" disagree on its physical side`,
        "axes",
      );
    }
    const wanted = [...desired][0];
    if (wanted === undefined) continue;
    if (axis.spec.position !== undefined && axis.spec.position !== wanted) {
      fail(
        "invalid-chart-axes",
        `Chart axis "${axis.name}" position "${axis.spec.position}" conflicts with its explicit crossing controls`,
        `axes.${axis.name}.position`,
      );
    }
    axis.position = wanted;
  }

  for (const axis of firstUse) {
    let crossing: ParsedAxisCrossing | undefined;
    for (const partner of partnersOf(axis)) {
      const candidate =
        explicitCrossing(partner) ??
        rawCrossingForPosition(axis, partner, axis.position!);
      if (crossing === undefined) {
        crossing = candidate;
        continue;
      }
      if (!sameCrossing(crossing, candidate)) {
        fail(
          "invalid-chart-axes",
          `Shared crossing controls for axis "${axis.name}" disagree; use an explicit position or separate axes`,
          "axes",
        );
      }
    }
    if (crossing === undefined) {
      fail(
        "invalid-chart-axes",
        `Chart axis "${axis.name}" is not crossed by another axis`,
        `axes.${axis.name}`,
      );
    }
    axis.crossing = crossing;
  }

  for (const [index, axis] of firstUse.entries()) {
    axis.id = nativeAxisIds[index]!;
  }
  for (const group of resolvedGroups) {
    const first = group.kind === "category" ? group.category : group.x;
    const second = group.kind === "category" ? group.value : group.y;
    first.crossAxisId ??= second.id!;
    second.crossAxisId ??= first.id!;
  }

  const parsed: ParsedChartAxis[] = firstUse.map((axis) => {
    const titleRotationDegrees =
      axis.direction === "vertical" ? (-90 as const) : undefined;
    return axis.spec.kind !== "value"
      ? {
          kind: "category",
          name: axis.name,
          id: axis.id!,
          crossAxisId: axis.crossAxisId!,
          direction: axis.direction!,
          position: axis.position!,
          crossing: axis.crossing!,
          ...(titleRotationDegrees === undefined
            ? {}
            : { titleRotationDegrees }),
          spec: axis.spec,
        }
      : {
          kind: "value",
          name: axis.name,
          id: axis.id!,
          crossAxisId: axis.crossAxisId!,
          direction: axis.direction!,
          position: axis.position!,
          crossing: axis.crossing!,
          ...(titleRotationDegrees === undefined
            ? {}
            : { titleRotationDegrees }),
          spec: axis.spec,
        };
  });

  const parsedByDraft = new Map(
    firstUse.map((axis, index) => [axis, parsed[index]!]),
  );
  const groupAxes: ResolvedParsedGroupAxes[] = resolvedGroups.map((group) =>
    group.kind === "category"
      ? {
          kind: "category",
          category: parsedByDraft.get(group.category) as ParsedCategoryAxis,
          value: parsedByDraft.get(group.value) as ParsedValueAxis,
        }
      : {
          kind: "xy",
          x: parsedByDraft.get(group.x) as ParsedValueAxis,
          y: parsedByDraft.get(group.y) as ParsedValueAxis,
        },
  );
  return { axes: parsed, groupAxes };
}
