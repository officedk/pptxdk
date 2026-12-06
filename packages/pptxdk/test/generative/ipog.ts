/**
 * Deterministic covering-array generator (IPOG) for parametric property generation.
 *
 * The generator never uses randomness: sorting, growth order, tie-breaking and completion all
 * follow explicit rules so the same public property model yields byte-identical case matrices on
 * every machine and run.
 */

export type CoveringParameter<Value = unknown> = {
  /** Stable ASCII path used for ordering and diagnostics. */
  readonly path: string;
  readonly values: readonly Value[];
};

export type CoveringArrayPlan<Value = unknown> = {
  /** Parameters sorted by domain size (descending) then ASCII path. */
  readonly parameters: readonly CoveringParameter<Value>[];
  /** Index into `parameters` for every column of every row. */
  readonly rows: readonly (readonly number[])[];
};

const unset = -1;

function compareText(left: string, right: string): number {
  return left < right ? -1 : left > right ? 1 : 0;
}

function normalize<Value>(
  parameters: readonly CoveringParameter<Value>[],
  strength: number,
): readonly CoveringParameter<Value>[] {
  if (!Number.isInteger(strength) || strength < 1) {
    throw new RangeError(
      `Covering-array strength must be a positive integer, received ${String(strength)}.`,
    );
  }
  const seen = new Set<string>();
  for (const parameter of parameters) {
    if (parameter.values.length === 0) {
      throw new RangeError(
        `Covering parameter ${JSON.stringify(parameter.path)} has an empty value domain.`,
      );
    }
    if (seen.has(parameter.path)) {
      throw new RangeError(
        `Covering parameter path ${JSON.stringify(parameter.path)} is duplicated.`,
      );
    }
    seen.add(parameter.path);
  }
  return [...parameters].sort(
    (left, right) =>
      right.values.length - left.values.length ||
      compareText(left.path, right.path),
  );
}

function combinationKeys(
  columns: readonly number[],
  size: number,
): readonly (readonly number[])[] {
  if (size === 0) return [[]];
  const result: number[][] = [];
  const choose = (start: number, picked: number[]): void => {
    if (picked.length === size) {
      result.push([...picked]);
      return;
    }
    for (let index = start; index < columns.length; index += 1) {
      picked.push(columns[index]!);
      choose(index + 1, picked);
      picked.pop();
    }
  };
  choose(0, []);
  return result;
}

type UncoveredTuple = {
  readonly key: string;
  /** Columns in ascending order; `columns.length === strength`. */
  readonly columns: readonly number[];
  /** Value indexes aligned with `columns`. */
  readonly values: readonly number[];
};

function tupleKey(
  columns: readonly number[],
  values: readonly number[],
): string {
  return `${columns.join(",")}|${values.join(",")}`;
}

function* valueCombinations(
  parameters: readonly CoveringParameter[],
  columns: readonly number[],
): Generator<readonly number[]> {
  const values = Array.from({ length: columns.length }, () => 0);
  const limits = columns.map((column) => parameters[column]!.values.length);
  while (true) {
    yield [...values];
    let position = values.length - 1;
    while (position >= 0) {
      values[position] = values[position]! + 1;
      if (values[position]! < limits[position]!) break;
      values[position] = 0;
      position -= 1;
    }
    if (position < 0) return;
  }
}

function cartesianRows(
  parameters: readonly CoveringParameter[],
  count: number,
): number[][] {
  const rows: number[][] = [];
  if (count === 0) return [[]];
  const limits = parameters
    .slice(0, count)
    .map((parameter) => parameter.values.length);
  const current = Array.from({ length: count }, () => 0);
  while (true) {
    rows.push([...current]);
    let position = count - 1;
    while (position >= 0) {
      current[position] = current[position]! + 1;
      if (current[position]! < limits[position]!) break;
      current[position] = 0;
      position -= 1;
    }
    if (position < 0) return rows;
  }
}

function coverageKeysForRow(
  parameters: readonly CoveringParameter[],
  row: readonly number[],
  lastColumn: number,
  strength: number,
): readonly string[] {
  const columns = Array.from({ length: lastColumn + 1 }, (_, index) => index);
  const keys: string[] = [];
  for (const subset of combinationKeys(columns, strength)) {
    keys.push(
      tupleKey(
        subset,
        subset.map((column) => row[column]!),
      ),
    );
  }
  return keys;
}

function buildUncovered(
  parameters: readonly CoveringParameter[],
  nextColumn: number,
  strength: number,
): Map<string, UncoveredTuple> {
  const uncovered = new Map<string, UncoveredTuple>();
  const existing = Array.from({ length: nextColumn }, (_, index) => index);
  const combinations = combinationKeys(existing, strength - 1);
  for (const columns of combinations) {
    for (const values of valueCombinations(parameters, columns)) {
      for (
        let value = 0;
        value < parameters[nextColumn]!.values.length;
        value += 1
      ) {
        const tupleColumns = [...columns, nextColumn];
        const tupleValues = [...values, value];
        const key = tupleKey(tupleColumns, tupleValues);
        uncovered.set(key, { key, columns: tupleColumns, values: tupleValues });
      }
    }
  }
  return uncovered;
}

function removeCovered(
  uncovered: Map<string, UncoveredTuple>,
  keys: readonly string[],
): void {
  for (const key of keys) uncovered.delete(key);
}

function valueFrequency(
  rows: readonly (readonly number[])[],
  column: number,
): number[] {
  const counts = [0];
  for (const row of rows) {
    const value = row[column];
    if (value === undefined || value === unset) continue;
    counts[value] = (counts[value] ?? 0) + 1;
  }
  return counts;
}

function compatible(row: readonly number[], tuple: UncoveredTuple): boolean {
  for (let index = 0; index < tuple.columns.length; index += 1) {
    const cell = row[tuple.columns[index]!]!;
    if (cell !== unset && cell !== tuple.values[index]!) return false;
  }
  return true;
}

function fillRow(
  row: number[],
  tuple: UncoveredTuple,
  parameters: readonly CoveringParameter[],
  strength: number,
): readonly string[] {
  for (let index = 0; index < tuple.columns.length; index += 1) {
    row[tuple.columns[index]!] = tuple.values[index]!;
  }
  return coverageKeysForRow(
    parameters,
    row,
    tuple.columns[tuple.columns.length - 1]!,
    strength,
  );
}

/**
 * Builds a deterministic covering array with the requested strength.
 *
 * `strength = 1` produces one value per parameter; when the parameter count is at most the
 * strength the full Cartesian product is returned because every cross-field combination is a
 * valid `t`-way tuple.
 */
export function generateCoveringArrayPlan<Value>(
  parameters: readonly CoveringParameter<Value>[],
  strength: number,
): CoveringArrayPlan<Value> {
  const sorted = normalize(parameters, strength);
  if (sorted.length === 0) return { parameters: sorted, rows: [] };
  if (sorted.length <= strength) {
    return { parameters: sorted, rows: cartesianRows(sorted, sorted.length) };
  }

  const rows = cartesianRows(sorted, strength);
  for (let nextColumn = strength; nextColumn < sorted.length; nextColumn += 1) {
    for (const row of rows) row.push(unset);
    let uncovered = buildUncovered(sorted, nextColumn, strength);

    // Horizontal growth: extend every existing row with the value that covers most pending tuples.
    for (const row of rows) {
      const frequencies = valueFrequency(rows, nextColumn);
      let bestValue = 0;
      let bestCovered = -1;
      for (
        let value = 0;
        value < sorted[nextColumn]!.values.length;
        value += 1
      ) {
        let covered = 0;
        for (const columns of combinationKeys(
          Array.from({ length: nextColumn }, (_, index) => index),
          strength - 1,
        )) {
          const values = columns.map((column) => row[column]!);
          if (
            uncovered.has(
              tupleKey([...columns, nextColumn], [...values, value]),
            )
          ) {
            covered += 1;
          }
        }
        if (
          covered > bestCovered ||
          (covered === bestCovered &&
            (frequencies[value] ?? 0) < (frequencies[bestValue] ?? 0))
        ) {
          bestCovered = covered;
          bestValue = value;
        }
      }
      row[nextColumn] = bestValue;
      removeCovered(
        uncovered,
        coverageKeysForRow(sorted, row, nextColumn, strength),
      );
    }

    // Vertical growth: fill pending tuples into compatible partial rows or append new ones.
    const verticalStart = rows.length;
    for (const tuple of [...uncovered.values()].sort((left, right) =>
      compareText(left.key, right.key),
    )) {
      if (!uncovered.has(tuple.key)) continue;
      let target: number[] | undefined;
      for (let index = verticalStart; index < rows.length; index += 1) {
        if (compatible(rows[index]!, tuple)) {
          target = rows[index]!;
          break;
        }
      }
      if (target === undefined) {
        target = Array.from({ length: nextColumn + 1 }, () => unset);
        rows.push(target);
      }
      removeCovered(uncovered, fillRow(target, tuple, sorted, strength));
    }

    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      const row = rows[rowIndex]!;
      for (let column = 0; column <= nextColumn; column += 1) {
        if (row[column] === unset) {
          row[column] = rowIndex % sorted[column]!.values.length;
        }
      }
    }
  }

  return { parameters: sorted, rows };
}

/** Convenience alias returning only the generated index rows. */
export function generateCoveringArray<Value>(
  parameters: readonly CoveringParameter<Value>[],
  strength: number,
): readonly (readonly number[])[] {
  return generateCoveringArrayPlan(parameters, strength).rows;
}
