export const tablePlacements = {
  table: [{ slot: "canvas", accepts: ["row"] }],
  row: [{ slot: "row", accepts: ["cell"] }],
  cell: [{ slot: "cell", accepts: ["paragraph", "inline", "literal"] }],
} as const;
