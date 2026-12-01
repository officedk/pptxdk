export const motionPlacements = {
  "motion-scope": [{ slot: "canvas", accepts: ["canvas"] }],
  "motion-step": [
    { label: "Step", slot: "canvas", accepts: ["canvas"] },
    { slot: "paragraph-step", accepts: ["paragraph"] },
  ],
} as const;
