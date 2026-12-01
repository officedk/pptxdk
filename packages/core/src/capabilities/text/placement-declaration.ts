export const textPlacements = {
  text: [
    {
      slot: "canvas",
      accepts: ["paragraph", "inline", "literal", "paragraph-step"],
    },
  ],
  paragraph: [{ slot: "paragraph", accepts: ["inline", "literal"] }],
  span: [{ slot: "inline", accepts: ["inline", "literal"] }],
  sup: [{ slot: "inline", accepts: ["inline", "literal"] }],
  sub: [{ slot: "inline", accepts: ["inline", "literal"] }],
  "date-time": [{ slot: "inline", accepts: [] }],
  "slide-number": [{ slot: "inline", accepts: [] }],
} as const;
