import type { AuthorValueExemption } from "./author-value-coverage.ts";

/**
 * Author schema fields that never reach written output. Every entry must explain why the field is
 * invisible in the PPTX; entries whose path disappears from the author schemas fail the check.
 */
export const authorValueExemptions: readonly AuthorValueExemption[] = [
  {
    path: "axes.*.min",
    reason:
      "Axis minimum is a custom schema accepting finite numeric or date bounds; authored bounds are concrete values, not an enumerable literal vocabulary.",
  },
  {
    path: "axes.*.style.fontFamily",
    reason:
      "Chart axis font references are runtime Font objects validated by a custom schema; concrete faces and weights are enumerated at their own schema paths.",
  },
  {
    path: "axes.*.style.fontFamily.faces[].data",
    reason:
      "Font face bytes are resource data, not author-selectable literal values.",
  },
  {
    path: "morphKey",
    reason:
      "Morph keys are runtime handles created by morphKey(); their identity is generated per object and has no enumerable literal vocabulary.",
  },
  {
    path: "themeOverride.fonts.major",
    reason:
      "Theme fonts are runtime Font objects validated by a custom schema; concrete families are authored but not enumerable as literals.",
  },
  {
    path: "enter.type",
    reason:
      "Repeated entrance effects are declared by the schema but resolve only supports repeated emphasis; repeated entrance declarations are rejected before any output is written.",
  },
  {
    path: "enter.count",
    reason:
      "Entrance repetition is rejected by resolve; only emphasis breathing accepts a repeat count, so no passing chart scenario can author this field.",
  },
  {
    path: "exit.type",
    reason:
      "Repeated exit effects are declared by the schema but resolve only supports repeated emphasis; repeated exit declarations are rejected before any output is written.",
  },
];
