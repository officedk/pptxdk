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

function coverageKeysForNewColumn(
  row: readonly number[],
  prefixCombinations: readonly (readonly number[])[],
  nextColumn: number,
): readonly string[] {
  const nextValue = row[nextColumn]!;
  if (nextValue === unset) return [];
  const keys: string[] = [];
  for (const columns of prefixCombinations) {
    let complete = true;
    const values: number[] = [];
    for (const column of columns) {
      const value = row[column]!;
      if (value === unset) {
        complete = false;
        break;
      }
      values.push(value);
    }
    if (!complete) continue;
    keys.push(tupleKey([...columns, nextColumn], [...values, nextValue]));
  }
  return keys;
}

function buildUncovered(
  parameters: readonly CoveringParameter[],
  prefixCombinations: readonly (readonly number[])[],
  nextColumn: number,
): Map<string, UncoveredTuple> {
  const uncovered = new Map<string, UncoveredTuple>();
  const nextDomain = parameters[nextColumn]!.values.length;
  for (const columns of prefixCombinations) {
    for (const values of valueCombinations(parameters, columns)) {
      for (let value = 0; value < nextDomain; value += 1) {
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
  prefixCombinations: readonly (readonly number[])[],
  nextColumn: number,
): readonly string[] {
  for (let index = 0; index < tuple.columns.length; index += 1) {
    row[tuple.columns[index]!] = tuple.values[index]!;
  }
  return coverageKeysForNewColumn(row, prefixCombinations, nextColumn);
}

/**
 * Specialized pairwise (`strength === 2`) column extension using a dense `Uint8Array` bitset so
 * large full-surface declaration matrices build in milliseconds while keeping exact IPOG order.
 */
function extendPairwiseColumn(
  sorted: readonly CoveringParameter[],
  rows: number[][],
  nextColumn: number,
): void {
  const nextDomain = sorted[nextColumn]!.values.length;
  const colOffsets = new Int32Array(nextColumn);
  let totalPrefixValues = 0;
  for (let col = 0; col < nextColumn; col += 1) {
    colOffsets[col] = totalPrefixValues;
    totalPrefixValues += sorted[col]!.values.length;
  }
  const uncovered = new Uint8Array(totalPrefixValues * nextDomain);
  uncovered.fill(1);
  let remaining = uncovered.length;

  const frequencies = new Int32Array(nextDomain);
  for (const row of rows) {
    row.push(unset);
    let bestValue = 0;
    let bestCovered = -1;
    if (remaining > 0) {
      for (let value = 0; value < nextDomain; value += 1) {
        let covered = 0;
        for (let col = 0; col < nextColumn; col += 1) {
          const idx = (colOffsets[col]! + row[col]!) * nextDomain + value;
          covered += uncovered[idx]!;
        }
        if (
          covered > bestCovered ||
          (covered === bestCovered &&
            frequencies[value]! < frequencies[bestValue]!)
        ) {
          bestCovered = covered;
          bestValue = value;
        }
      }
    } else {
      for (let value = 1; value < nextDomain; value += 1) {
        if (frequencies[value]! < frequencies[bestValue]!) bestValue = value;
      }
    }
    row[nextColumn] = bestValue;
    frequencies[bestValue] = frequencies[bestValue]! + 1;
    if (remaining > 0) {
      for (let col = 0; col < nextColumn; col += 1) {
        const idx = (colOffsets[col]! + row[col]!) * nextDomain + bestValue;
        if (uncovered[idx] === 1) {
          uncovered[idx] = 0;
          remaining -= 1;
        }
      }
    }
  }

  if (remaining > 0) {
    const pending: {
      readonly key: string;
      readonly col: number;
      readonly colValue: number;
      readonly nextValue: number;
      readonly idx: number;
    }[] = [];
    for (let col = 0; col < nextColumn; col += 1) {
      const colDomain = sorted[col]!.values.length;
      const base = colOffsets[col]!;
      for (let colValue = 0; colValue < colDomain; colValue += 1) {
        const rowBase = (base + colValue) * nextDomain;
        for (let nextValue = 0; nextValue < nextDomain; nextValue += 1) {
          const idx = rowBase + nextValue;
          if (uncovered[idx] === 1) {
            pending.push({
              key: `${col},${nextColumn}|${colValue},${nextValue}`,
              col,
              colValue,
              nextValue,
              idx,
            });
          }
        }
      }
    }
    pending.sort((left, right) => compareText(left.key, right.key));

    const verticalStart = rows.length;
    for (const tuple of pending) {
      if (uncovered[tuple.idx] === 0) continue;
      let target: number[] | undefined;
      for (let index = verticalStart; index < rows.length; index += 1) {
        const candidate = rows[index]!;
        const cCell = candidate[tuple.col]!;
        const nCell = candidate[nextColumn]!;
        if (
          (cCell === unset || cCell === tuple.colValue) &&
          (nCell === unset || nCell === tuple.nextValue)
        ) {
          target = candidate;
          break;
        }
      }
      if (target === undefined) {
        target = Array.from({ length: nextColumn + 1 }, () => unset);
        rows.push(target);
      }
      target[tuple.col] = tuple.colValue;
      target[nextColumn] = tuple.nextValue;
      for (let col = 0; col < nextColumn; col += 1) {
        const value = target[col]!;
        if (value === unset) continue;
        const idx = (colOffsets[col]! + value) * nextDomain + tuple.nextValue;
        uncovered[idx] = 0;
      }
    }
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
    if (strength === 2) {
      extendPairwiseColumn(sorted, rows, nextColumn);
      continue;
    }
    for (const row of rows) row.push(unset);
    const existing = Array.from({ length: nextColumn }, (_, index) => index);
    const prefixCombinations = combinationKeys(existing, strength - 1);
    const uncovered = buildUncovered(sorted, prefixCombinations, nextColumn);

    // Horizontal growth: extend every existing row with the value that covers most pending tuples.
    // The per-column value frequencies are maintained incrementally instead of rescanning all rows
    // for every row (which made this loop quadratic in the row count).
    const frequencies = Array.from(
      { length: sorted[nextColumn]!.values.length },
      () => 0,
    );
    for (const row of rows) {
      let bestValue = 0;
      let bestCovered = -1;
      for (
        let value = 0;
        value < sorted[nextColumn]!.values.length;
        value += 1
      ) {
        let covered = 0;
        for (const columns of prefixCombinations) {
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
      frequencies[bestValue] = (frequencies[bestValue] ?? 0) + 1;
      removeCovered(
        uncovered,
        coverageKeysForNewColumn(row, prefixCombinations, nextColumn),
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
      removeCovered(
        uncovered,
        fillRow(target, tuple, prefixCombinations, nextColumn),
      );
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
